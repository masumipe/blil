# -*- coding: utf-8 -*-
"""BLIL SQL database layer.

SQLite database (``D:/blil/blil.db``) holding every input record that drives
the BLIL five-year recovery outputs (DOCX / PPTX / XLSX).  The single source
of truth remains ``blil_drivers.json``; this module loads it into normalized
SQL tables and can read it back so the application can generate its output
from the database instead of the JSON file.

Tables
------
meta                       entity / document metadata (key/value text)
years                      forecast horizon 2027-2031
base_balance_sheet         base balance sheet items (BDT million)
base_nine_month_pl         base nine-month P&L items (BDT million)
base_notes                 free-text base notes (reconciliation note)
disbursement               per-year disbursement total + scheme disbursement
disbursement_params        legacy/core/scheme amortisation, new NPL formation pct
disbursement_mix           segment mix shares (Corporate / SME / Retail / Refinance)
npl                        per-year cash recovery, waiver, write-off, provision top-up
npl_write_off_names        named write-off accounts
funding                    per-year deposit collection/encashment, bank liability
                           repayment, new borrowings, capital injection, funding cost
funding_params             corporate/individual share, facility share,
                           refinance share & cost
pricing                    per-year lending yield, cost of funds, dividend income
pricing_params             scheme yield, treasury yield, other income pct
costs                      per-year base opex
cost_params                team size / existing / monthly cost / growth
treasury_and_tax           cash conversion, cash floor, tax rate
borrowers                  named borrower accounts: outstanding, NPL share,
                           pipeline, status, action
other_pipeline             other named pipeline accounts
market_macro / market_banks / market_rates   market indicator rows
market_benchmarks          benchmark rates (key/value)
governance_actions / governance_gates / governance_resolutions
scenarios                  base / downside / upside scenario definitions
prior_draft_conflicts / prior_draft_loopholes / prior_draft_debug_log
                           prior-draft conflict & remediation register
groups                     group / customer / account hierarchy: group registry
customers                  customers under a group (agreement, loan type, amounts)
accounts                   accounts under a customer; account_number is the Old Account
                           from Portfolio 30.10.2026.xls
"""

from __future__ import annotations

import argparse
import json
import sqlite3
from pathlib import Path
from typing import Any

BLIL_ROOT = Path(__file__).resolve().parent
DEFAULT_DB = BLIL_ROOT / "blil.db"
DRIVERS_PATH = BLIL_ROOT / "blil_drivers.json"

YEARS = [2027, 2028, 2029, 2030, 2031]

SCHEMA = """
PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS interest_suspense (
    key   TEXT PRIMARY KEY,
    value REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS interest_suspense_notes (
    key   TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS meta (
    key   TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS years (
    year     INTEGER PRIMARY KEY,
    position INTEGER NOT NULL UNIQUE
);

CREATE TABLE IF NOT EXISTS base_balance_sheet (
    item  TEXT PRIMARY KEY,
    value REAL NOT NULL,
    unit  TEXT NOT NULL DEFAULT 'BDT million'
);

CREATE TABLE IF NOT EXISTS base_nine_month_pl (
    item  TEXT PRIMARY KEY,
    value REAL NOT NULL,
    unit  TEXT NOT NULL DEFAULT 'BDT million'
);

CREATE TABLE IF NOT EXISTS base_notes (
    item  TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS disbursement (
    year    INTEGER PRIMARY KEY REFERENCES years(year),
    total   REAL NOT NULL,
    scheme  REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS disbursement_params (
    key   TEXT PRIMARY KEY,
    value REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS disbursement_mix (
    segment TEXT PRIMARY KEY,
    share   REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS npl (
    year                       INTEGER PRIMARY KEY REFERENCES years(year),
    cash_recovery              REAL NOT NULL,
    waiver                     REAL NOT NULL,
    write_off                  REAL NOT NULL,
    provision_top_up_charge    REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS npl_write_off_names (
    name TEXT PRIMARY KEY
);

CREATE TABLE IF NOT EXISTS funding (
    year                        INTEGER PRIMARY KEY REFERENCES years(year),
    public_deposit_collection   REAL NOT NULL,
    public_deposit_encashment   REAL NOT NULL,
    bank_liability_repayment    REAL NOT NULL,
    new_bank_borrowings         REAL NOT NULL,
    capital_injection           REAL NOT NULL,
    new_funding_cost            REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS funding_params (
    key   TEXT PRIMARY KEY,
    value REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS pricing (
    year           INTEGER PRIMARY KEY REFERENCES years(year),
    lending_yield  REAL NOT NULL,
    cost_of_funds  REAL NOT NULL,
    dividend_income REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS pricing_params (
    key   TEXT PRIMARY KEY,
    value REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS costs (
    year     INTEGER PRIMARY KEY REFERENCES years(year),
    base_opex REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS cost_params (
    key   TEXT PRIMARY KEY,
    value REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS treasury_and_tax (
    key   TEXT PRIMARY KEY,
    value REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS borrowers (
    position   INTEGER PRIMARY KEY AUTOINCREMENT,
    name       TEXT NOT NULL UNIQUE,
    outstanding   REAL NOT NULL,
    npl_share     REAL NOT NULL,
    pipeline      REAL NOT NULL,
    status        TEXT NOT NULL,
    action        TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS other_pipeline (
    position INTEGER PRIMARY KEY AUTOINCREMENT,
    name     TEXT NOT NULL UNIQUE,
    amount   REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS market_macro (
    indicator TEXT PRIMARY KEY,
    value_1   TEXT,
    value_2   TEXT,
    value_3   TEXT,
    source    TEXT
);

CREATE TABLE IF NOT EXISTS market_banks (
    indicator TEXT PRIMARY KEY,
    value_1   TEXT,
    value_2   TEXT,
    value_3   TEXT,
    source    TEXT
);

CREATE TABLE IF NOT EXISTS market_rates (
    indicator TEXT PRIMARY KEY,
    value_1   TEXT,
    value_2   TEXT,
    value_3   TEXT,
    source    TEXT
);

CREATE TABLE IF NOT EXISTS market_benchmarks (
    key   TEXT PRIMARY KEY,
    value REAL NOT NULL
);

CREATE TABLE IF NOT EXISTS market_meta (
    key   TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS governance_actions (
    step_id   TEXT PRIMARY KEY,
    action    TEXT NOT NULL,
    owner     TEXT NOT NULL,
    due_date  TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS governance_gates (
    gate_id    TEXT PRIMARY KEY,
    gate_date  TEXT NOT NULL,
    condition  TEXT NOT NULL,
    fallback   TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS governance_resolutions (
    position   INTEGER PRIMARY KEY AUTOINCREMENT,
    resolution TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS scenarios (
    scenario    TEXT PRIMARY KEY,
    label       TEXT NOT NULL,
    description TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS prior_draft_conflicts (
    position   INTEGER PRIMARY KEY AUTOINCREMENT,
    field      TEXT NOT NULL,
    issue      TEXT NOT NULL,
    resolution TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS prior_draft_loopholes (
    position   INTEGER PRIMARY KEY AUTOINCREMENT,
    area       TEXT NOT NULL,
    issue      TEXT NOT NULL,
    remediation TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS prior_draft_debug_log (
    position INTEGER PRIMARY KEY AUTOINCREMENT,
    module   TEXT NOT NULL,
    issue    TEXT NOT NULL,
    fix      TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS groups (
    position   INTEGER PRIMARY KEY AUTOINCREMENT,
    group_name TEXT NOT NULL UNIQUE,
    source     TEXT NOT NULL,
    as_of      TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS customers (
    position        INTEGER PRIMARY KEY AUTOINCREMENT,
    group_id        INTEGER NOT NULL REFERENCES groups(position),
    group_name      TEXT NOT NULL,
    customer_name   TEXT NOT NULL,
    agreement_no    TEXT,
    loan_type       TEXT,
    sanctioned_amount REAL,
    amount_outstanding REAL,
    UNIQUE(group_id, customer_name)
);

CREATE TABLE IF NOT EXISTS accounts (
    position        INTEGER PRIMARY KEY AUTOINCREMENT,
    customer_id     INTEGER NOT NULL REFERENCES customers(position),
    group_name      TEXT NOT NULL,
    customer_name   TEXT NOT NULL,
    account_number  TEXT NOT NULL UNIQUE,
    account_title   TEXT,
    branch          TEXT,
    current_balance REAL,
    UNIQUE(customer_id, account_number)
);
"""

# --------------------------------------------------------------------------- schema

def init_db(db_path: str | Path = DEFAULT_DB) -> Path:
    """Create the BLIL SQL database and all tables. Idempotent."""
    db_path = Path(db_path)
    con = sqlite3.connect(db_path)
    try:
        con.executescript(SCHEMA)
        con.commit()
    finally:
        con.close()
    return db_path


# --------------------------------------------------------------------------- load from drivers JSON

def _years_rows(drivers: dict) -> list[tuple[int, int]]:
    return [(y, i) for i, y in enumerate(drivers["years"])]


def _base_rows(drivers: dict) -> tuple[list, list, list]:
    base = drivers["base"]
    pl = base["nine_month_pl"]
    balance = [
        ("loans", base["loans"]), ("npl", base["npl"]), ("provision", base["provision"]),
        ("public_deposits", base["public_deposits"]), ("bank_term_deposits", base["bank_term_deposits"]),
        ("borrowings", base["borrowings"]), ("cash", base["cash"]), ("cash_in_banks", base["cash_in_banks"]),
        ("cash_in_hand", base["cash_in_hand"]), ("investments", base["investments"]),
        ("fixed_assets", base["fixed_assets"]), ("other_assets", base["other_assets"]),
        ("other_liabilities_incl_provision", base["other_liabilities_incl_provision"]),
        ("equity", base["equity"]), ("tax_loss_carryforward", base["tax_loss_carryforward"]),
        ("minimum_capital_requirement", base["minimum_capital_requirement"]),
    ]
    pl_rows = [(k, float(v)) for k, v in pl.items()]
    notes = [("reconciliation_note", base.get("reconciliation_note", ""))]
    return balance, pl_rows, notes


def _disbursement_rows(drivers: dict) -> tuple[list, list, list]:
    dis = drivers["disbursement"]
    years = drivers["years"]
    rows = [(years[i], float(dis["total"][i]), float(dis.get("scheme_disbursement", [0] * len(years))[i]))
            for i in range(len(years))]
    params = [
        ("legacy_amortisation", float(dis["legacy_amortisation"])),
        ("core_amortisation", float(dis["core_amortisation"])),
        ("scheme_amortisation", float(dis["scheme_amortisation"])),
        ("new_npl_formation_pct", float(dis["new_npl_formation_pct"])),
    ]
    mix = [(seg, float(share)) for seg, share in dis["mix"].items()]
    return rows, params, mix


def _npl_rows(drivers: dict) -> tuple[list, list]:
    npl = drivers["npl"]
    years = drivers["years"]
    rows = [(years[i], float(npl["cash_recovery"][i]), float(npl["waiver"][i]),
             float(npl["write_off"][i]), float(npl["provision_top_up_charge"][i]))
            for i in range(len(years))]
    names = [(name,) for name in npl.get("write_off_names", [])]
    return rows, names


def _funding_rows(drivers: dict) -> tuple[list, list]:
    fund = drivers["funding"]
    years = drivers["years"]
    rows = [(years[i], float(fund["public_deposit_collection"][i]), float(fund["public_deposit_encashment"][i]),
             float(fund["bank_liability_repayment"][i]), float(fund.get("new_bank_borrowings", [0] * len(years))[i]),
             float(fund.get("capital_injection", [0] * len(years))[i]), float(fund["new_funding_cost"][i]))
            for i in range(len(years))]
    params = [
        ("corporate_share", float(fund.get("corporate_share", 0.6))),
        ("individual_share", float(fund.get("individual_share", 0.4))),
        ("funding_facility_share", float(fund.get("funding_facility_share", 1.0))),
        ("refinance_share", float(fund.get("refinance_share", 0.0))),
        ("refinance_cost", float(fund.get("refinance_cost", 0.0))),
        ("renewal_rate", float(fund.get("renewal_rate", 0.80))),
        ("encashment_rate", float(fund.get("encashment_rate", 0.10))),
    ]
    return rows, params


def _pricing_rows(drivers: dict) -> tuple[list, list]:
    pr = drivers["pricing"]
    years = drivers["years"]
    rows = [(years[i], float(pr["lending_yield"][i]), float(pr["cost_of_funds"][i]),
             float(pr["dividend_income"][i])) for i in range(len(years))]
    params = [
        ("scheme_yield", float(pr.get("scheme_yield", 0.0))),
        ("treasury_yield", float(pr.get("treasury_yield", 0.0))),
        ("other_income_pct_of_disbursement", float(pr.get("other_income_pct_of_disbursement", 0.0))),
    ]
    return rows, params


def _costs_rows(drivers: dict) -> tuple[list, list]:
    cost = drivers["costs"]
    years = drivers["years"]
    rows = [(years[i], float(cost["base_opex"][i])) for i in range(len(years))]
    params = [
        ("team_size", float(cost["team_size"])),
        ("team_existing", float(cost["team_existing"])),
        ("team_cost_monthly_m", float(cost["team_cost_monthly_m"])),
        ("team_cost_growth", float(cost["team_cost_growth"])),
    ]
    return rows, params


def _treasury_rows(drivers: dict) -> list:
    tt = drivers["treasury_and_tax"]
    return [
        ("cash_conversion", float(tt["cash_conversion"])),
        ("cash_floor", float(tt["cash_floor"])),
        ("tax_rate", float(tt["tax_rate"])),
    ]


def _borrower_rows(drivers: dict) -> list:
    return [
        (b["name"], float(b["outstanding"]), float(b["npl_share"]), float(b["pipeline"]),
         b["status"], b["action"])
        for b in drivers.get("borrowers", [])
    ]


def _other_pipeline_rows(drivers: dict) -> list:
    return [(x["name"], float(x["amount"])) for x in drivers.get("other_pipeline", [])]


def _market_rows(drivers: dict) -> tuple[list, list, list, list]:
    market = drivers.get("market", {})
    def rows(key):
        out = []
        for row in market.get(key, []):
            indicator = row[0]
            vals = list(row[1:4])
            while len(vals) < 3:
                vals.append(None)
            source = row[4] if len(row) > 4 else None
            out.append((indicator, vals[0], vals[1], vals[2], source))
        return out
    return rows("macro"), rows("banks"), rows("rates"), [
        (k, float(v)) for k, v in market.get("benchmarks", {}).items()
    ]


def _governance_rows(drivers: dict) -> tuple[list, list, list]:
    gov = drivers.get("governance", {})
    actions = [(a[0], a[1], a[2], a[3]) for a in gov.get("actions", [])]
    gates = [(g[0], g[1], g[2], g[3]) for g in gov.get("gates", [])]
    resolutions = [(r,) for r in gov.get("resolutions", [])]
    return actions, gates, resolutions


def _scenario_rows(drivers: dict) -> list:
    out = []
    for name, sc in drivers.get("scenarios", {}).items():
        out.append((name, sc.get("label", ""), sc.get("description", "")))
    return out


def _prior_draft_rows(drivers: dict) -> tuple[list, list, list]:
    pd = drivers.get("prior_draft_register", {})
    conflicts = [(c[0], c[1], c[2]) for c in pd.get("conflicts", [])]
    loopholes = [(l[0], l[1], l[2]) for l in pd.get("loopholes", [])]
    debug = [(d[0], d[1], d[2]) for d in pd.get("debug_log", [])]
    return conflicts, loopholes, debug


def _interest_suspense_rows(drivers: dict) -> tuple[list, list]:
    susp = drivers.get("interest_suspense", {})
    vals = [("opening_suspense", float(susp.get("opening_suspense", 0.0)))]
    notes = [(k, str(v)) for k, v in susp.items() if k != "opening_suspense"]
    return vals, notes


def _meta_rows(drivers: dict) -> list:
    meta = drivers.get("meta", {})
    rows = []
    for key in ("entity", "short_name", "document_title", "deck_title", "subtitle",
                "base_date", "prepared_for", "prepared_by", "date", "status",
                "unit", "currency", "horizon"):
        if key in meta:
            rows.append((key, str(meta[key])))
    sources = meta.get("sources")
    if sources:
        rows.append(("sources", str(sources)))
    return rows


def load_from_drivers(drivers: dict, db_path: str | Path = DEFAULT_DB) -> Path:
    """Insert every input record from ``drivers`` into the SQL database."""
    db_path = Path(db_path)
    init_db(db_path)
    con = sqlite3.connect(db_path)
    try:
        cur = con.cursor()
        cur.execute("BEGIN")
        for table in ("prior_draft_debug_log", "prior_draft_loopholes", "prior_draft_conflicts",
                      "scenarios", "governance_resolutions", "governance_gates",
                      "governance_actions", "market_benchmarks", "market_meta",
                      "market_rates", "market_banks", "market_macro", "other_pipeline", "borrowers",
                      "treasury_and_tax", "cost_params", "costs", "pricing_params",
                      "pricing", "funding_params", "funding", "interest_suspense_notes",
                      "interest_suspense", "npl_write_off_names",
                      "npl", "disbursement_mix", "disbursement_params", "disbursement",
                      "base_notes", "base_nine_month_pl", "base_balance_sheet",
                      "years", "meta"):
            cur.execute(f"DELETE FROM {table}")

        cur.executemany("INSERT INTO meta (key, value) VALUES (?, ?)", _meta_rows(drivers))
        cur.executemany("INSERT INTO years (year, position) VALUES (?, ?)", _years_rows(drivers))

        balance, pl_rows, notes = _base_rows(drivers)
        cur.executemany("INSERT INTO base_balance_sheet (item, value) VALUES (?, ?)", balance)
        cur.executemany("INSERT INTO base_nine_month_pl (item, value) VALUES (?, ?)", pl_rows)
        cur.executemany("INSERT INTO base_notes (item, value) VALUES (?, ?)", notes)

        dis_rows, dis_params, dis_mix = _disbursement_rows(drivers)
        cur.executemany("INSERT INTO disbursement (year, total, scheme) VALUES (?, ?, ?)", dis_rows)
        cur.executemany("INSERT INTO disbursement_params (key, value) VALUES (?, ?)", dis_params)
        cur.executemany("INSERT INTO disbursement_mix (segment, share) VALUES (?, ?)", dis_mix)

        npl_rows, npl_names = _npl_rows(drivers)
        cur.executemany(
            "INSERT INTO npl (year, cash_recovery, waiver, write_off, provision_top_up_charge) "
            "VALUES (?, ?, ?, ?, ?)", npl_rows)
        cur.executemany("INSERT INTO npl_write_off_names (name) VALUES (?)", npl_names)

        fund_rows, fund_params = _funding_rows(drivers)
        cur.executemany(
            "INSERT INTO funding (year, public_deposit_collection, public_deposit_encashment, "
            "bank_liability_repayment, new_bank_borrowings, capital_injection, new_funding_cost) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)", fund_rows)
        cur.executemany("INSERT INTO funding_params (key, value) VALUES (?, ?)", fund_params)

        pr_rows, pr_params = _pricing_rows(drivers)
        cur.executemany(
            "INSERT INTO pricing (year, lending_yield, cost_of_funds, dividend_income) "
            "VALUES (?, ?, ?, ?)", pr_rows)
        cur.executemany("INSERT INTO pricing_params (key, value) VALUES (?, ?)", pr_params)

        cost_rows, cost_params = _costs_rows(drivers)
        cur.executemany("INSERT INTO costs (year, base_opex) VALUES (?, ?)", cost_rows)
        cur.executemany("INSERT INTO cost_params (key, value) VALUES (?, ?)", cost_params)

        cur.executemany("INSERT INTO treasury_and_tax (key, value) VALUES (?, ?)",
                        _treasury_rows(drivers))
        susp_vals, susp_notes = _interest_suspense_rows(drivers)
        cur.executemany("INSERT INTO interest_suspense (key, value) VALUES (?, ?)", susp_vals)
        cur.executemany("INSERT INTO interest_suspense_notes (key, value) VALUES (?, ?)",
                        susp_notes)
        cur.executemany(
            "INSERT INTO borrowers (name, outstanding, npl_share, pipeline, status, action) "
            "VALUES (?, ?, ?, ?, ?, ?)", _borrower_rows(drivers))
        cur.executemany("INSERT INTO other_pipeline (name, amount) VALUES (?, ?)",
                        _other_pipeline_rows(drivers))

        macro, banks, rates, benchmarks = _market_rows(drivers)
        cur.executemany(
            "INSERT INTO market_macro (indicator, value_1, value_2, value_3, source) "
            "VALUES (?, ?, ?, ?, ?)", macro)
        cur.executemany(
            "INSERT INTO market_banks (indicator, value_1, value_2, value_3, source) "
            "VALUES (?, ?, ?, ?, ?)", banks)
        cur.executemany(
            "INSERT INTO market_rates (indicator, value_1, value_2, value_3, source) "
            "VALUES (?, ?, ?, ?, ?)", rates)
        cur.executemany("INSERT INTO market_benchmarks (key, value) VALUES (?, ?)", benchmarks)
        ms = drivers.get("market", {}).get("sources")
        if ms is not None:
            if isinstance(ms, (list, tuple)):
                ms = "; ".join(str(s) for s in ms)
            cur.execute("INSERT INTO market_meta (key, value) VALUES (?, ?)", ("sources", str(ms)))

        actions, gates, resolutions = _governance_rows(drivers)
        cur.executemany(
            "INSERT INTO governance_actions (step_id, action, owner, due_date) VALUES (?, ?, ?, ?)",
            actions)
        cur.executemany(
            "INSERT INTO governance_gates (gate_id, gate_date, condition, fallback) "
            "VALUES (?, ?, ?, ?)", gates)
        cur.executemany("INSERT INTO governance_resolutions (resolution) VALUES (?)", resolutions)

        cur.executemany(
            "INSERT INTO scenarios (scenario, label, description) VALUES (?, ?, ?)",
            _scenario_rows(drivers))

        conflicts, loopholes, debug = _prior_draft_rows(drivers)
        cur.executemany(
            "INSERT INTO prior_draft_conflicts (field, issue, resolution) VALUES (?, ?, ?)",
            conflicts)
        cur.executemany(
            "INSERT INTO prior_draft_loopholes (area, issue, remediation) VALUES (?, ?, ?)",
            loopholes)
        cur.executemany(
            "INSERT INTO prior_draft_debug_log (module, issue, fix) VALUES (?, ?, ?)", debug)

        con.commit()
    finally:
        con.close()
    return db_path


def load_drivers_file(db_path: str | Path = DEFAULT_DB) -> Path:
    """Convenience: load ``blil_drivers.json`` into the database."""
    from blil_pipeline import drivers as drv  # local import to avoid hard coupling
    drv_dict = drv.load_drivers(DRIVERS_PATH, create=False)
    return load_from_drivers(drv_dict, db_path)


# --------------------------------------------------------------------------- read back from SQL

def _kv(con, table: str) -> dict:
    return {row[0]: row[1] for row in con.execute(f"SELECT key, value FROM {table}")}


def _farr(con, table: str, col: str, n: int) -> list[float]:
    rows = con.execute(f"SELECT {col} FROM {table} ORDER BY year").fetchall()
    return [float(r[0]) for r in rows]


def _mix_dict(con) -> dict:
    return {seg: float(share) for seg, share in
            con.execute("SELECT segment, share FROM disbursement_mix").fetchall()}


def load_drivers_from_db(db_path: str | Path = DEFAULT_DB) -> dict[str, Any]:
    """Read the drivers dictionary back from the SQL database.

    The returned dict mirrors the shape of ``blil_drivers.json`` (same keys
    and list layout used by ``blil_pipeline.model``), so it can be dropped
    in wherever ``drivers.load_drivers()`` is used.
    """
    db_path = Path(db_path)
    con = sqlite3.connect(db_path)
    try:
        meta = _kv(con, "meta")
        years = [r[0] for r in con.execute("SELECT year FROM years ORDER BY position")]

        base = {
            item: float(value) for item, value in
            con.execute("SELECT item, value FROM base_balance_sheet").fetchall()
        }
        pl = {
            item: float(value) for item, value in
            con.execute("SELECT item, value FROM base_nine_month_pl").fetchall()
        }
        notes = {item: value for item, value in
                 con.execute("SELECT item, value FROM base_notes").fetchall()}
        if "reconciliation_note" in notes:
            base["reconciliation_note"] = notes["reconciliation_note"]
        base["nine_month_pl"] = pl

        n = len(years)
        disb_total = _farr(con, "disbursement", "total", n)
        scheme_disb = _farr(con, "disbursement", "scheme", n)
        disb_params = _kv(con, "disbursement_params")
        mix = _mix_dict(con)
        disb = {
            "total": disb_total,
            "mix": mix,
            "scheme_disbursement": scheme_disb,
            "legacy_amortisation": disb_params["legacy_amortisation"],
            "core_amortisation": disb_params["core_amortisation"],
            "scheme_amortisation": disb_params["scheme_amortisation"],
            "new_npl_formation_pct": disb_params["new_npl_formation_pct"],
        }

        npl_rec = _farr(con, "npl", "cash_recovery", n)
        waiver = _farr(con, "npl", "waiver", n)
        writeoff = _farr(con, "npl", "write_off", n)
        charge = _farr(con, "npl", "provision_top_up_charge", n)
        write_off_names = [r[0] for r in
                           con.execute("SELECT name FROM npl_write_off_names ORDER BY name")]
        npl = {
            "cash_recovery": npl_rec, "waiver": waiver, "write_off": writeoff,
            "provision_top_up_charge": charge, "write_off_names": write_off_names,
            "write_off_memo": "BLI Capital Ltd. is a subsidiary and sits outside the standalone "
                              "loan book (memo only).",
        }

        fund = {
            "public_deposit_collection": _farr(con, "funding", "public_deposit_collection", n),
            "public_deposit_encashment": _farr(con, "funding", "public_deposit_encashment", n),
            "corporate_share": float(_kv(con, "funding_params")["corporate_share"]),
            "individual_share": float(_kv(con, "funding_params")["individual_share"]),
            "bank_liability_repayment": _farr(con, "funding", "bank_liability_repayment", n),
            "new_bank_borrowings": _farr(con, "funding", "new_bank_borrowings", n),
            "funding_facility_share": float(_kv(con, "funding_params")["funding_facility_share"]),
            "new_funding_cost": _farr(con, "funding", "new_funding_cost", n),
            "capital_injection": _farr(con, "funding", "capital_injection", n),
            "refinance_share": float(_kv(con, "funding_params")["refinance_share"]),
            "refinance_cost": float(_kv(con, "funding_params")["refinance_cost"]),
        }

        pr = {
            "lending_yield": _farr(con, "pricing", "lending_yield", n),
            "cost_of_funds": _farr(con, "pricing", "cost_of_funds", n),
            "scheme_yield": float(_kv(con, "pricing_params")["scheme_yield"]),
            "treasury_yield": float(_kv(con, "pricing_params")["treasury_yield"]),
            "other_income_pct_of_disbursement": float(
                _kv(con, "pricing_params")["other_income_pct_of_disbursement"]),
            "dividend_income": _farr(con, "pricing", "dividend_income", n),
        }

        cost = {
            "base_opex": _farr(con, "costs", "base_opex", n),
            "team_size": float(_kv(con, "cost_params")["team_size"]),
            "team_existing": float(_kv(con, "cost_params")["team_existing"]),
            "team_cost_monthly_m": float(_kv(con, "cost_params")["team_cost_monthly_m"]),
            "team_cost_growth": float(_kv(con, "cost_params")["team_cost_growth"]),
        }
        tt = _kv(con, "treasury_and_tax")
        treasury_and_tax = {
            "cash_conversion": float(tt["cash_conversion"]),
            "cash_floor": float(tt["cash_floor"]),
            "tax_rate": float(tt["tax_rate"]),
        }
        susp_val = _kv(con, "interest_suspense")
        susp_note = _kv(con, "interest_suspense_notes")
        interest_suspense = {"opening_suspense": float(susp_val.get("opening_suspense", 0.0))}
        interest_suspense.update(susp_note)

        borrowers = [
            {"name": name, "outstanding": outst, "npl_share": share, "pipeline": pipe,
             "status": status, "action": action}
            for name, outst, share, pipe, status, action in con.execute(
                "SELECT name, outstanding, npl_share, pipeline, status, action "
                "FROM borrowers ORDER BY position")
        ]
        other_pipeline = [
            {"name": name, "amount": amount}
            for name, amount in con.execute(
                "SELECT name, amount FROM other_pipeline ORDER BY position")
        ]

        def market_rows(table):
            return [list(r) for r in con.execute(
                f"SELECT indicator, value_1, value_2, value_3, source FROM {table}")]
        market = {
            "sources": _kv(con, "market_meta").get("sources", ""),
            "macro": market_rows("market_macro"),
            "banks": market_rows("market_banks"),
            "rates": market_rows("market_rates"),
            "benchmarks": _kv(con, "market_benchmarks"),
        }

        actions = [[r[0], r[1], r[2], r[3]] for r in
                   con.execute("SELECT step_id, action, owner, due_date FROM governance_actions "
                               "ORDER BY step_id")]
        gates = [[r[0], r[1], r[2], r[3]] for r in
                 con.execute("SELECT gate_id, gate_date, condition, fallback FROM governance_gates "
                             "ORDER BY gate_id")]
        resolutions = [r[0] for r in
                       con.execute("SELECT resolution FROM governance_resolutions ORDER BY position")]
        governance = {"actions": actions, "gates": gates, "resolutions": resolutions}

        scenarios = {
            name: {"label": label, "description": desc}
            for name, label, desc in con.execute(
                "SELECT scenario, label, description FROM scenarios")
        }

        conflicts = [list(r) for r in
                     con.execute("SELECT field, issue, resolution FROM prior_draft_conflicts "
                                 "ORDER BY position")]
        loopholes = [list(r) for r in
                     con.execute("SELECT area, issue, remediation FROM prior_draft_loopholes "
                                 "ORDER BY position")]
        debug = [list(r) for r in
                 con.execute("SELECT module, issue, fix FROM prior_draft_debug_log ORDER BY position")]
        prior_draft_register = {
            "conflicts": conflicts, "loopholes": loopholes, "debug_log": debug,
        }

        sources_text = meta.get("sources", "")
        sources = sources_text if sources_text else ""

        return {
            "meta": {
                "entity": meta.get("entity", ""),
                "short_name": meta.get("short_name", ""),
                "document_title": meta.get("document_title", ""),
                "deck_title": meta.get("deck_title", ""),
                "subtitle": meta.get("subtitle", ""),
                "base_date": meta.get("base_date", ""),
                "prepared_for": meta.get("prepared_for", ""),
                "prepared_by": meta.get("prepared_by", ""),
                "date": meta.get("date", ""),
                "status": meta.get("status", ""),
                "unit": meta.get("unit", ""),
                "currency": meta.get("currency", ""),
                "horizon": meta.get("horizon", ""),
                "sources": sources,
            },
            "years": years,
            "base": base,
            "disbursement": disb,
            "npl": npl,
            "funding": fund,
            "pricing": pr,
            "costs": cost,
            "treasury_and_tax": treasury_and_tax,
            "interest_suspense": interest_suspense,
            "borrowers": borrowers,
            "other_pipeline": other_pipeline,
            "market": market,
            "governance": governance,
            "scenarios": scenarios,
            "prior_draft_register": prior_draft_register,
        }
    finally:
        con.close()


# --------------------------------------------------------------------------- import from input files

INPUT_FILES = {
    "deposits": "Input_Files/DEPOSIT.xls",
}

XL_EPOCH = __import__("datetime").datetime(1899, 12, 30)
from datetime import timedelta as _timedelta

XLSX_INPUT = "Input_Files/Data_Top 20 Exposures_2026.xlsx"
XLSX_SHEET = "31.10.2026"
XLS_INPUT = "Input_Files/Portfolio 30.10.2026.xls"
XLS_SHEET = "Sheet1"


def _xl_date(v: Any) -> str:
    """Convert Excel serial date to ISO string."""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return str(v)
    return (XL_EPOCH + _timedelta(days=v)).strftime("%Y-%m-%d")


def import_deposits_xls(path: str | Path = None, db_path: str | Path = DEFAULT_DB) -> int:
    """Import ``Input_Files/DEPOSIT.xls`` into the ``deposits`` SQL table.

    Reads every account row from the .xls workbook and upserts it into
    ``deposits`` keyed by ``Account_No``.  Returns the row count.
    """
    import xlrd

    if path is None:
        path = BLIL_ROOT / INPUT_FILES["deposits"]
    path = Path(path)
    db_path = Path(db_path)
    init_db(db_path)

    wb = xlrd.open_workbook(str(path))
    sh = wb.sheet_by_index(0)
    headers = [sh.cell_value(0, c) for c in range(sh.ncols)]

    def safe_col(h: str) -> str:
        s = h.replace("\n", " ").replace(" ", "_").replace("/", "_").replace("\\", "_").strip("_")
        return "".join(ch for ch in s if ch.isalnum() or ch == "_")

    cols = [safe_col(h) for h in headers]
    col_sql = ", ".join(f'"{c}" TEXT' for c in cols)

    con = sqlite3.connect(db_path)
    try:
        cur = con.cursor()
        cur.execute(f"DROP TABLE IF EXISTS deposits")
        cur.execute(f"CREATE TABLE deposits ({col_sql})")

        rows = []
        for r in range(1, sh.nrows):
            vals = []
            for c in range(sh.ncols):
                v = sh.cell_value(r, c)
                if c in (11, 12, 15) and isinstance(v, (int, float)):
                    v = _xl_date(v)
                vals.append(v)
            rows.append(tuple(vals))

        placeholders = ", ".join(["?"] * sh.ncols)
        cur.executemany(f"INSERT INTO deposits VALUES ({placeholders})", rows)
        con.commit()
        count = cur.execute("SELECT COUNT(*) FROM deposits").fetchone()[0]
    finally:
        con.close()
    return count


def _old_account_str(v: Any) -> str:
    """Normalize an Old Account value: float-integer serials become plain int strings."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def _money(v: Any) -> float:
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def read_exposure_groups(path: str | Path = XLSX_INPUT, sheet: str = XLSX_SHEET) -> list[dict]:
    """Read Group / Customer / agreement rows from the exposure workbook.

    Expects the sheet carrying ``Group Name`` (latest date sheet, e.g.
    ``31.10.2026``) to have a header row whose first cell is ``Sl.`` followed by
    ``Group Name | Client's Name | Agreement | Loan Type | Sanctioned amount |
    Amount Outstanding``.  Blank groups are filed under ``(Ungrouped)``.
    Returns one dict per customer row.
    """
    import openpyxl

    path = Path(path)
    wb = openpyxl.load_workbook(str(path), data_only=True)
    if sheet not in wb.sheetnames:
        raise ValueError(f"sheet {sheet!r} not in {path}; available: {wb.sheetnames}")
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    header_idx = None
    for i, r in enumerate(rows[:10]):
        if r and r[0] is not None and str(r[0]).strip() == "Sl.":
            header_idx = i
            break
    if header_idx is None:
        raise ValueError(f"no header row (first cell 'Sl.') found in {path}!{sheet}")
    headers = [str(h).strip() if h is not None else "" for h in rows[header_idx]]
    out: list[dict] = []
    for r in rows[header_idx + 1:]:
        if not r or r[0] is None:
            continue
        rec = dict(zip(headers, r))
        customer = str(rec.get("Client's Name") or "").strip()
        if not customer:
            continue
        group = str(rec.get("Group Name") or "").strip()
        out.append(
            {
                "group": group if group else "(Ungrouped)",
                "customer": customer,
                "agreement_no": _old_account_str(rec.get("Agreement")),
                "loan_type": str(rec.get("Loan Type") or "").strip() or None,
                "sanctioned_amount": _money(rec.get("Sanctioned amount")),
                "amount_outstanding": _money(rec.get("Amount Outstanding")),
            }
        )
    return out


def read_portfolio_accounts(path: str | Path = XLS_INPUT, sheet: str = XLS_SHEET) -> dict[str, dict]:
    """Read Portfolio 30.10.2026.xls accounts keyed by normalized Old Account.

    Returns {old_account_str: {"account": <new account>, "old_account": str,
    "title": <Account Title>, "branch": <Branch>, "current_balance": float}}.
    """
    import xlrd

    path = Path(path)
    wb = xlrd.open_workbook(str(path))
    sh = wb.sheet_by_name(sheet)
    hdr = [sh.cell_value(0, c) for c in range(sh.ncols)]
    idx = {name: i for i, name in enumerate(hdr)}
    for need in ("Old Account", "Account", "Account Title", "Branch", "Current Balance"):
        if need not in idx:
            raise ValueError(f"Portfolio sheet {sheet!r} missing column {need!r}")
    accounts: dict[str, dict] = {}
    for i in range(1, sh.nrows):
        old = _old_account_str(sh.cell_value(i, idx["Old Account"]))
        if not old:
            continue
        accounts[old] = {
            "account": str(sh.cell_value(i, idx["Account"])).strip(),
            "old_account": old,
            "title": str(sh.cell_value(i, idx["Account Title"])).strip(),
            "branch": str(sh.cell_value(i, idx["Branch"])).strip(),
            "current_balance": _money(sh.cell_value(i, idx["Current Balance"])),
        }
    return accounts


def import_exposure_hierarchy(
    path_xlsx: str | Path = XLSX_INPUT,
    path_xls: str | Path = XLS_INPUT,
    db_path: str | Path = DEFAULT_DB,
) -> dict[str, int]:
    """Ingest the Group -> Customer -> Account hierarchy into SQL.

    Groups and customers come from ``Data_Top 20 Exposures_2026.xlsx``
    (sheet ``31.10.2026``: Group Name / Client's Name / agreement / amounts).
    Each customer is linked to Portfolio 30.10.2026.xls by matching the
    exposure ``Agreement`` number to the Portfolio ``Old Account`` column;
    that Old Account becomes the account ``account_number``.

    One group has one or more customers; each customer may have one or more
    accounts.  Returns a mapping of table name -> row count imported.
    """
    db_path = Path(db_path)
    init_db(db_path)

    groups_rows = read_exposure_groups(path_xlsx, XLSX_SHEET)
    portfolio = read_portfolio_accounts(path_xls, XLS_SHEET)

    con = sqlite3.connect(db_path)
    try:
        cur = con.cursor()
        cur.execute("BEGIN")
        cur.execute("DELETE FROM accounts")
        cur.execute("DELETE FROM customers")
        cur.execute("DELETE FROM groups")

        as_of = XLSX_SHEET
        source = Path(path_xlsx).name
        group_ids: dict[str, int] = {}
        for g in sorted({r["group"] for r in groups_rows}):
            cur.execute(
                "INSERT INTO groups (group_name, source, as_of) VALUES (?, ?, ?)",
                (g, source, as_of),
            )
            group_ids[g] = cur.execute("SELECT last_insert_rowid()").fetchone()[0]

        accounts_inserted = 0
        unmatched = 0
        for r in groups_rows:
            gid = group_ids[r["group"]]
            cur.execute(
                "INSERT INTO customers (group_id, group_name, customer_name, "
                "agreement_no, loan_type, sanctioned_amount, amount_outstanding) "
                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                (
                    gid,
                    r["group"],
                    r["customer"],
                    r["agreement_no"] or None,
                    r["loan_type"],
                    r["sanctioned_amount"],
                    r["amount_outstanding"],
                ),
            )
            cid = cur.execute("SELECT last_insert_rowid()").fetchone()[0]
            acct = portfolio.get(r["agreement_no"]) if r["agreement_no"] else None
            if acct:
                cur.execute(
                    "INSERT INTO accounts (customer_id, group_name, customer_name, "
                    "account_number, account_title, branch, current_balance) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?)",
                    (
                        cid,
                        r["group"],
                        r["customer"],
                        acct["old_account"],
                        acct["title"] or None,
                        acct["branch"] or None,
                        acct["current_balance"],
                    ),
                )
                accounts_inserted += 1
            else:
                unmatched += 1
        con.commit()
    finally:
        con.close()

    return {
        "groups": len(group_ids),
        "customers": len(groups_rows),
        "accounts": accounts_inserted,
        "unmatched_customers": unmatched,
    }


def load_groups(db_path: str | Path = DEFAULT_DB) -> list[dict]:
    con = sqlite3.connect(db_path)
    try:
        return [
            {"position": p, "group_name": name, "source": src, "as_of": a}
            for p, name, src, a in con.execute(
                "SELECT position, group_name, source, as_of FROM groups ORDER BY position"
            )
        ]
    finally:
        con.close()


def load_customers(
    db_path: str | Path = DEFAULT_DB, group_name: str | None = None
) -> list[dict]:
    con = sqlite3.connect(db_path)
    try:
        if group_name is None:
            rows = con.execute(
                "SELECT position, group_id, group_name, customer_name, agreement_no, "
                "loan_type, sanctioned_amount, amount_outstanding "
                "FROM customers ORDER BY position"
            )
        else:
            rows = con.execute(
                "SELECT position, group_id, group_name, customer_name, agreement_no, "
                "loan_type, sanctioned_amount, amount_outstanding "
                "FROM customers WHERE group_name = ? ORDER BY position",
                (group_name,),
            )
        return [
            {
                "position": p,
                "group_id": gid,
                "group_name": gn,
                "customer_name": cn,
                "agreement_no": an,
                "loan_type": lt,
                "sanctioned_amount": sa,
                "amount_outstanding": ao,
            }
            for p, gid, gn, cn, an, lt, sa, ao in rows
        ]
    finally:
        con.close()


def load_accounts(
    db_path: str | Path = DEFAULT_DB, customer_id: int | None = None
) -> list[dict]:
    con = sqlite3.connect(db_path)
    try:
        if customer_id is None:
            rows = con.execute(
                "SELECT position, customer_id, group_name, customer_name, "
                "account_number, account_title, branch, current_balance "
                "FROM accounts ORDER BY position"
            )
        else:
            rows = con.execute(
                "SELECT position, customer_id, group_name, customer_name, "
                "account_number, account_title, branch, current_balance "
                "FROM accounts WHERE customer_id = ? ORDER BY position",
                (customer_id,),
            )
        return [
            {
                "position": p,
                "customer_id": cid,
                "group_name": gn,
                "customer_name": cn,
                "account_number": acct,
                "account_title": title,
                "branch": br,
                "current_balance": cb,
            }
            for p, cid, gn, cn, acct, title, br, cb in rows
        ]
    finally:
        con.close()


def import_input_files(db_path: str | Path = DEFAULT_DB) -> dict[str, int]:
    """Import every configured input file into SQL tables.

    Returns a mapping of table name → row count imported.
    """
    results: dict[str, int] = {}
    for table, rel in INPUT_FILES.items():
        if table == "deposits":
            results[table] = import_deposits_xls(rel, db_path)
    results.update(import_exposure_hierarchy(db_path=db_path))
    return results


# --------------------------------------------------------------------------- read back from SQL (deposits-aware)

def _deposits_summary(con) -> dict[str, Any]:
    """Aggregate the deposits table into a TDR interest-expense view.

    Uses actual TDR data (Principal_Amt, Rate, Maturity_Date) from the
    deposits table (imported from Input_Files/DEPOSIT.xls) to compute
    per-year interest expense for 2027-2031, considering:

    * Maturity — all historical TDRs have matured (dates 2018-2023), so
      every account faces a renewal/encashment decision each year.
    * Renewal trend — share of maturing principal that rolls over.
    * Encashment trend — share of maturing principal that is withdrawn,
      derived from funding.public_deposit_encashment.
    * New deposits — added from public_deposit_collection each year.

    Returns a dict with per-year interest expense and supporting detail.
    """
    try:
        rows = con.execute(
            "SELECT \"Principal_Amt\", Rate, \"Maturity_Date\" FROM deposits "
            "WHERE \"PROD_NM\" LIKE 'TDR%'"
        ).fetchall()
    except sqlite3.Error:
        return {}

    # --- existing TDR portfolio (all matured; used as opening base) ---
    total_principal = 0.0
    weighted_rate_sum = 0.0
    for principal, rate, _mat in rows:
        try:
            p = abs(float(principal or 0))
            r = float(rate or 0)
            if p > 0 and r > 0:
                total_principal += p
                weighted_rate_sum += p * r
        except (ValueError, TypeError):
            continue
    weighted_avg_rate = weighted_rate_sum / total_principal if total_principal else 0.0

    # --- renewal / encashment parameters ---
    try:
        renewal_rate = float(_kv(con, "funding_params").get("renewal_rate", 0.80))
    except (KeyError, TypeError, ValueError):
        renewal_rate = 0.80
    try:
        encashment_rate = float(_kv(con, "funding_params").get("encashment_rate", 0.10))
    except (KeyError, TypeError, ValueError):
        encashment_rate = 0.10

    # --- per-year projection ---
    years = [2027, 2028, 2029, 2030, 2031]
    interest_by_year: dict[str, float] = {}
    balance_by_year: dict[str, float] = {}

    opening_balance = total_principal
    for y in years:
        # Interest on opening balance (full-year convention)
        interest = opening_balance * weighted_avg_rate / 100.0

        # New deposits added this year (from funding collection)
        try:
            new_coll = float(
                con.execute(
                    "SELECT public_deposit_collection FROM funding WHERE year = ?",
                    (y,),
                ).fetchone()[0]
            )
        except (TypeError, ValueError, sqlite3.Error):
            new_coll = 0.0

        # Encashment this year (from funding encashment)
        try:
            encash = float(
                con.execute(
                    "SELECT public_deposit_encashment FROM funding WHERE year = ?",
                    (y,),
                ).fetchone()[0]
            )
        except (TypeError, ValueError, sqlite3.Error):
            encash = 0.0

        # Maturing portion: renewal_rate stays, encashment_rate leaves
        renewed = opening_balance * renewal_rate
        encashed_from_maturing = opening_balance * encashment_rate

        # Closing balance = renewed + new collections - direct encashments
        closing_balance = renewed + new_coll - encash
        if closing_balance < 0:
            closing_balance = 0.0

        interest_by_year[str(y)] = interest
        balance_by_year[str(y)] = {
            "opening": opening_balance,
            "interest": interest,
            "renewed": renewed,
            "encashed": encash,
            "new_collection": new_coll,
            "closing": closing_balance,
        }
        opening_balance = closing_balance

    return {
        "interest_expense_by_year": interest_by_year,
        "interest_expense": [interest_by_year[str(y)] for y in years],
        "total_principal": total_principal,
        "weighted_avg_rate": weighted_avg_rate,
        "account_count": con.execute(
            "SELECT COUNT(*) FROM deposits WHERE \"PROD_NM\" LIKE 'TDR%'"
        ).fetchone()[0],
        "by_year": balance_by_year,
    }


def load_drivers_from_db(db_path: str | Path = DEFAULT_DB) -> dict[str, Any]:
    """Read the drivers dictionary back from the SQL database.

    The returned dict mirrors the shape of ``blil_drivers.json`` (same keys
    and list layout used by ``blil_pipeline.model``), so it can be dropped
    in wherever ``drivers.load_drivers()`` is used.  All values come from SQL
    tables, which are populated either from ``blil_drivers.json`` (``load``)
    or from the input files under ``Input_Files/`` (``import``).
    """
    db_path = Path(db_path)
    con = sqlite3.connect(db_path)
    try:
        meta = _kv(con, "meta")
        years = [r[0] for r in con.execute("SELECT year FROM years ORDER BY position")]

        base = {
            item: float(value) for item, value in
            con.execute("SELECT item, value FROM base_balance_sheet").fetchall()
        }
        pl = {
            item: float(value) for item, value in
            con.execute("SELECT item, value FROM base_nine_month_pl").fetchall()
        }
        notes = {item: value for item, value in
                 con.execute("SELECT item, value FROM base_notes").fetchall()}
        if "reconciliation_note" in notes:
            base["reconciliation_note"] = notes["reconciliation_note"]
        base["nine_month_pl"] = pl

        n = len(years)
        disb_total = _farr(con, "disbursement", "total", n)
        scheme_disb = _farr(con, "disbursement", "scheme", n)
        disb_params = _kv(con, "disbursement_params")
        mix = _mix_dict(con)
        disb = {
            "total": disb_total,
            "mix": mix,
            "scheme_disbursement": scheme_disb,
            "legacy_amortisation": disb_params["legacy_amortisation"],
            "core_amortisation": disb_params["core_amortisation"],
            "scheme_amortisation": disb_params["scheme_amortisation"],
            "new_npl_formation_pct": disb_params["new_npl_formation_pct"],
        }

        npl_rec = _farr(con, "npl", "cash_recovery", n)
        waiver = _farr(con, "npl", "waiver", n)
        writeoff = _farr(con, "npl", "write_off", n)
        charge = _farr(con, "npl", "provision_top_up_charge", n)
        write_off_names = [r[0] for r in
                           con.execute("SELECT name FROM npl_write_off_names ORDER BY name")]
        npl = {
            "cash_recovery": npl_rec, "waiver": waiver, "write_off": writeoff,
            "provision_top_up_charge": charge, "write_off_names": write_off_names,
            "write_off_memo": "BLI Capital Ltd. is a subsidiary and sits outside the standalone "
                              "loan book (memo only).",
        }

        fund = {
            "public_deposit_collection": _farr(con, "funding", "public_deposit_collection", n),
            "public_deposit_encashment": _farr(con, "funding", "public_deposit_encashment", n),
            "corporate_share": float(_kv(con, "funding_params")["corporate_share"]),
            "individual_share": float(_kv(con, "funding_params")["individual_share"]),
            "bank_liability_repayment": _farr(con, "funding", "bank_liability_repayment", n),
            "new_bank_borrowings": _farr(con, "funding", "new_bank_borrowings", n),
            "funding_facility_share": float(_kv(con, "funding_params")["funding_facility_share"]),
            "new_funding_cost": _farr(con, "funding", "new_funding_cost", n),
            "capital_injection": _farr(con, "funding", "capital_injection", n),
            "refinance_share": float(_kv(con, "funding_params")["refinance_share"]),
            "refinance_cost": float(_kv(con, "funding_params")["refinance_cost"]),
        }

        pr = {
            "lending_yield": _farr(con, "pricing", "lending_yield", n),
            "cost_of_funds": _farr(con, "pricing", "cost_of_funds", n),
            "scheme_yield": float(_kv(con, "pricing_params")["scheme_yield"]),
            "treasury_yield": float(_kv(con, "pricing_params")["treasury_yield"]),
            "other_income_pct_of_disbursement": float(
                _kv(con, "pricing_params")["other_income_pct_of_disbursement"]),
            "dividend_income": _farr(con, "pricing", "dividend_income", n),
        }

        cost = {
            "base_opex": _farr(con, "costs", "base_opex", n),
            "team_size": float(_kv(con, "cost_params")["team_size"]),
            "team_existing": float(_kv(con, "cost_params")["team_existing"]),
            "team_cost_monthly_m": float(_kv(con, "cost_params")["team_cost_monthly_m"]),
            "team_cost_growth": float(_kv(con, "cost_params")["team_cost_growth"]),
        }
        tt = _kv(con, "treasury_and_tax")
        treasury_and_tax = {
            "cash_conversion": float(tt["cash_conversion"]),
            "cash_floor": float(tt["cash_floor"]),
            "tax_rate": float(tt["tax_rate"]),
        }
        susp_val = _kv(con, "interest_suspense")
        susp_note = _kv(con, "interest_suspense_notes")
        interest_suspense = {"opening_suspense": float(susp_val.get("opening_suspense", 0.0))}
        interest_suspense.update(susp_note)

        borrowers = [
            {"name": name, "outstanding": outst, "npl_share": share, "pipeline": pipe,
             "status": status, "action": action}
            for name, outst, share, pipe, status, action in con.execute(
                "SELECT name, outstanding, npl_share, pipeline, status, action "
                "FROM borrowers ORDER BY position")
        ]
        other_pipeline = [
            {"name": name, "amount": amount}
            for name, amount in con.execute(
                "SELECT name, amount FROM other_pipeline ORDER BY position")
        ]

        def market_rows(table):
            return [list(r) for r in con.execute(
                f"SELECT indicator, value_1, value_2, value_3, source FROM {table}")]
        market = {
            "sources": _kv(con, "market_meta").get("sources", ""),
            "macro": market_rows("market_macro"),
            "banks": market_rows("market_banks"),
            "rates": market_rows("market_rates"),
            "benchmarks": _kv(con, "market_benchmarks"),
        }

        actions = [[r[0], r[1], r[2], r[3]] for r in
                   con.execute("SELECT step_id, action, owner, due_date FROM governance_actions "
                               "ORDER BY step_id")]
        gates = [[r[0], r[1], r[2], r[3]] for r in
                 con.execute("SELECT gate_id, gate_date, condition, fallback FROM governance_gates "
                             "ORDER BY gate_id")]
        resolutions = [r[0] for r in
                       con.execute("SELECT resolution FROM governance_resolutions ORDER BY position")]
        governance = {"actions": actions, "gates": gates, "resolutions": resolutions}

        scenarios = {
            name: {"label": label, "description": desc}
            for name, label, desc in con.execute(
                "SELECT scenario, label, description FROM scenarios")
        }

        conflicts = [list(r) for r in
                     con.execute("SELECT field, issue, resolution FROM prior_draft_conflicts "
                                 "ORDER BY position")]
        loopholes = [list(r) for r in
                     con.execute("SELECT area, issue, remediation FROM prior_draft_loopholes "
                                 "ORDER BY position")]
        debug = [list(r) for r in
                 con.execute("SELECT module, issue, fix FROM prior_draft_debug_log ORDER BY position")]
        prior_draft_register = {
            "conflicts": conflicts, "loopholes": loopholes, "debug_log": debug,
        }

        sources_text = meta.get("sources", "")
        sources = sources_text if sources_text else ""

        return {
            "meta": {
                "entity": meta.get("entity", ""),
                "short_name": meta.get("short_name", ""),
                "document_title": meta.get("document_title", ""),
                "deck_title": meta.get("deck_title", ""),
                "subtitle": meta.get("subtitle", ""),
                "base_date": meta.get("base_date", ""),
                "prepared_for": meta.get("prepared_for", ""),
                "prepared_by": meta.get("prepared_by", ""),
                "date": meta.get("date", ""),
                "status": meta.get("status", ""),
                "unit": meta.get("unit", ""),
                "currency": meta.get("currency", ""),
                "horizon": meta.get("horizon", ""),
                "sources": sources,
            },
            "years": years,
            "base": base,
            "disbursement": disb,
            "npl": npl,
            "funding": fund,
            "pricing": pr,
            "costs": cost,
            "treasury_and_tax": treasury_and_tax,
            "interest_suspense": interest_suspense,
            "borrowers": borrowers,
            "other_pipeline": other_pipeline,
            "market": market,
            "governance": governance,
            "scenarios": scenarios,
            "prior_draft_register": prior_draft_register,
            "deposits": _deposits_summary(con),
        }
    finally:
        con.close()


# --------------------------------------------------------------------------- CLI

def _counts(con) -> list[tuple[str, int]]:
    tables = [r[0] for r in con.execute(
        "SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")]
    out = []
    for t in tables:
        try:
            out.append((t, con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]))
        except sqlite3.Error:
            out.append((t, -1))
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="blil_db.py", description="BLIL SQL database tool")
    ap.add_argument("command", choices=["init", "load", "dump", "import"],
                    help="init = create schema, load = populate from blil_drivers.json, "
                    "import = bring input files from Input_Files/ into SQL, "
                    "dump = show table row counts")
    ap.add_argument("--db", default=str(DEFAULT_DB), help="database file path")
    ap.add_argument("--drivers", default=str(DRIVERS_PATH),
                    help="drivers JSON file path (load command only)")
    args = ap.parse_args(argv)

    if args.command == "init":
        path = init_db(args.db)
        print(f"database initialized: {path}")
        return 0

    if args.command == "load":
        from blil_pipeline import drivers as drv
        drv_dict = drv.load_drivers(args.drivers, create=False)
        path = load_from_drivers(drv_dict, args.db)
        con = sqlite3.connect(path)
        try:
            print(f"loaded drivers from {args.drivers} into {path}")
            for table, count in _counts(con):
                print(f"  {table}: {count}")
        finally:
            con.close()
        return 0

    if args.command == "dump":
        con = sqlite3.connect(args.db)
        try:
            for table, count in _counts(con):
                print(f"{table}: {count}")
        finally:
            con.close()
        return 0

    if args.command == "import":
        results = import_input_files(args.db)
        print("imported input files into SQL:")
        for table, count in results.items():
            print(f"  {table}: {count} rows")
        con = sqlite3.connect(args.db)
        try:
            for table, count in _counts(con):
                if table == "deposits":
                    print(f"  {table}: {count} rows")
        finally:
            con.close()
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
