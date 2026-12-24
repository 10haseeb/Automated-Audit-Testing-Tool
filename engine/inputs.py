"""Read the six-sheet Northbank template. Validate before exposing populations."""
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from types import SimpleNamespace

from openpyxl import load_workbook


def require(ok, message):
    if not ok:
        raise ValueError(message)


def money(value):
    require(isinstance(value, (float, int, Decimal)), "Missing numeric value. Recalculate and save in Excel.")
    return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def records(sheet, headers, optional=()):
    rows = list(sheet.values)
    require(rows[2] == tuple(headers.split("|")), f"Unexpected headers in {sheet.title}")
    result = []
    for n, row in enumerate(rows[3:], 4):
        if not any(v is not None for v in row):
            continue
        item = {}
        for key, value in zip(rows[2], row):
            where = f"{sheet.title} row {n} / {key}"
            if key not in optional:
                require(value is not None and str(value).strip(), "Missing " + where)
            if key.endswith("date"):
                require(isinstance(value, datetime), "Invalid " + where)
                value = value.date()
            if key in ("Debit", "Credit", "Net sales", "Net cost"):
                require(value == float(money(value)) and value >= 0, "Invalid " + where)
                value = money(value)
            item[key] = value
        result.append(item)
    require(result, f"Empty {sheet.title}")
    return result


def planning(p, fs):
    require([p[f"A{i}"].value for i in range(26, 34)] == [
        "Significant item", "Year-end window", "Late posting", "Round amount",
        "Invoice date gap", "Minimum random draw", "Random seed", "Financial year"
    ], "Expected Stage 3 testing settings at Audit Planning A26:B33")
    om, pm, trivial = [money(p[f"C{i}"].value) for i in (11, 12, 13)]
    benchmark = {"Pre-tax income": 13, "Revenue": 5, "Total assets": 23}[p["B10"].value]
    base = money(fs[f"B{benchmark}"].value)
    require(base == money(p["C10"].value) and 0 < trivial < pm < om < base, "Invalid materiality")
    for i, basis, result in [(11, base, om), (12, om, pm), (13, om, trivial)]:
        rate = p[f"B{i}"].value
        require(isinstance(rate, (int, float)) and money(basis * Decimal(str(rate))) == result,
                "Stale materiality. Recalculate and save in Excel.")
    limits = [p[f"B{i}"].value for i in range(27, 34)]
    require(all(isinstance(x, int) and x >= 0 for x in limits), "Expected nonnegative integer settings")
    days, late, multiple, gap, size, seed, year = limits
    require(late < 24 and multiple and size and str(year) == str(fs["B3"].value)
            and str(year - 1) == str(fs["C3"].value), "Check thresholds and financial year")
    require(money(p["B26"].value) == om, "Recalculate significant item threshold")
    rap = [list(row) for row in p.iter_rows(min_row=18, max_row=22, values_only=True)]
    require(all(all(row) for row in rap), "Incomplete RAP documentation")
    high = money(p["B34"].value)
    probability = Decimal(str(p["B35"].value))
    require(high > 0 and 0 < probability <= 1, "Check high-value limit and inclusion target")
    return SimpleNamespace(high=high, probability=probability, benchmark=p["B10"].value,
                           base=base, rates=[p[f"B{i}"].value for i in range(11,14)],
                           om=om, pm=pm, trivial=trivial, days=days, late=late, multiple=multiple,
                           gap=gap, size=size, seed=seed, end=date(year, 12, 31), rap=rap)


def reconcile(fs, balances, opening):
    prior = {i: money(fs[f"C{i}"].value) for i in range(17, 33)}
    mapping = {17: 1000, 18: 1100, 19: 1200, 21: 1500, 22: 1590,
               24: 2000, 25: 2100, 26: 2200, 28: 3000, 29: 3100}
    income = {5: 4000, 6: 5000, 8: 6100, 9: 6200, 10: 6300, 11: 6400, 12: 6500, 14: 6600}
    require(set(balances) <= set(mapping.values()) | set(income.values()), "Unmapped ledger accounts")
    require(set(opening) <= set(mapping.values()), "Invalid opening accounts")
    expected = {}
    for i, account in mapping.items():
        sign = -1 if account >= 1590 else 1
        require(opening[account] * sign == prior[i], f"Opening mismatch on {account}")
        expected[i] = balances[account] * sign
    for i, account in income.items():
        expected[i] = balances[account] * (-1 if i == 5 else 1)
    expected[7] = expected[5] - expected[6]
    expected[13] = expected[7] - sum(expected[i] for i in range(8, 13))
    expected[15] = expected[13] - expected[14]
    expected[29] += expected[15]
    for values in (prior, expected):
        totals = {20: sum(values[i] for i in (17, 18, 19)), 27: sum(values[i] for i in (24, 25, 26)),
                  30: values[28] + values[29]}
        totals[23] = totals[20] + values[21] - values[22]
        totals[31] = totals[27] + totals[30]
        totals[32] = totals[23] - totals[31]
        require(totals[32] == 0, "Balance sheet out of balance")
        if values is prior:
            require(all(prior[i] == v for i, v in totals.items()), "Comparative totals mismatch")
        values.update(totals)
    for i, value in expected.items():
        require(value == money(fs[f"B{i}"].value), f"Ledger mismatch at Financial Statements B{i}")
    return expected


def read_inputs(path):
    wb = load_workbook(path, data_only=True)
    fs = wb["Financial Statements"]
    cfg = planning(wb["Audit Planning"], fs)
    require(str(cfg.end.year) in wb["Client Information"]["A2"].value, "Client year mismatch")
    gl = records(wb["General Ledger"],
                 "Journal ID|Posting date|Source|Reference|Account|Account name|Debit|Credit|Description|Posted by|Approval|Time",
                 ("Approval",))
    sales = records(wb["Sales Records"],
                    "Invoice|Customer|Invoice date|Delivery date|Recognition date|Net sales|Delivery slip|Journal ID",
                    ("Journal ID",))
    purchases = records(wb["Purchase Records"],
                        "Voucher|Supplier|Invoice no.|Order no.|Receipt no.|Invoice date|Received date|Recognition date|Payment date|Net cost|Journal ID",
                        ("Journal ID",))
    groups = defaultdict(list)
    balances, opening = defaultdict(int), defaultdict(int)
    for line in gl:
        jid = line["Journal ID"]
        require(line["Posting date"].year == cfg.end.year and bool(line["Debit"]) != bool(line["Credit"]),
                f"Invalid ledger line {jid}")
        groups[jid].append(line)
        net = line["Debit"] - line["Credit"]
        balances[line["Account"]] += net
        if line["Source"] == "Opening":
            opening[line["Account"]] += net
    journals = {}
    for jid, lines in groups.items():
        first = lines[0]
        require(all(len({x[k] for x in lines}) == 1 for k in
                    ("Source", "Reference", "Posting date", "Posted by", "Time")), f"Inconsistent journal {jid}")
        amount = sum(x["Debit"] for x in lines)
        require(amount == sum(x["Credit"] for x in lines), f"Unbalanced journal {jid}")
        datetime.strptime(str(first["Time"]), "%H:%M")
        journals[jid] = dict(first, amount=amount, lines=lines)
    totals = reconcile(fs, balances, opening)
    linked = set()
    bank = defaultdict(list)
    for j in journals.values():
        if j["Source"] == "Bank":
            bank[j["Reference"]].append(j)
    for rows, source, key, field, debit, credit in [
        (sales, "Sales", "Invoice", "Net sales", 1100, 4000),
        (purchases, "Purchases", "Voucher", "Net cost", 1200, 2000)
    ]:
        require(len({t[key] for t in rows}) == len(rows), "Repeated record IDs in " + source)
        for t in rows:
            ref, jid, rec, amount = t[key], t["Journal ID"], t["Recognition date"], t[field]
            require(amount > 0 and rec.year in (cfg.end.year, cfg.end.year + 1), f"Invalid record {ref}")
            if rec <= cfg.end:
                j = journals.get(jid)
                require(j and jid not in linked and j["Source"] == source and j["Reference"] == ref
                        and j["Posting date"] == rec and j["amount"] == amount
                        and {(x["Account"], x["Debit"] > 0) for x in j["lines"]} == {(debit, True), (credit, False)},
                        f"Register mismatch {ref}")
                linked.add(jid)
            else:
                require(not jid, f"Unexpected current journal link {ref}")
            if source == "Purchases":
                payments = bank[ref]
                require(len(payments) == int(t["Payment date"] <= cfg.end) and
                        all(j["Posting date"] == t["Payment date"] and j["amount"] == amount for j in payments),
                        f"Payment mismatch {ref}")
    require(linked == {k for k, j in journals.items() if j["Source"] in ("Sales", "Purchases")},
            "Unmatched ledger sales or purchases")
    require(sum(t["Net sales"] for t in sales if t["Journal ID"]) == totals[5], "Sales total mismatch")
    return cfg, journals, sales, purchases, totals
