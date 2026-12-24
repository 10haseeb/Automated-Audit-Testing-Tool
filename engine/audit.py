"""Run audit screens against the Northbank template. No external files are searched."""
import csv
import random
import math
import re
from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path

from inputs import read_inputs

ROOT = Path(__file__).resolve().parent.parent
BOOK = ROOT / "Inputs.xlsx"
OUT = ROOT / "exports"
POTENTIAL = "Potential exception"
REVIEW = "Review only"
COLUMNS = ["test", "status", "reference", "journal", "date", "recorded_cad", "reason",
           "possible_effect", "exposure_cad", "follow_up"]


def journal_test(c, journals):
    for jid, j in journals.items():
        if j["Source"] == "Opening":
            continue
        date, amount = j["Posting date"], j["amount"]
        manual = j["Source"].casefold() == "manual"
        reasons = []
        missing = any(str(x["Approval"] or "").strip().casefold() in
                      {"", "none", "pending", "n/a", "unapproved"} for x in j["lines"])
        late = int(str(j["Time"]).split(":")[0]) >= c.late
        reclass = (any(1000 < x["Account"] < 1590 and x["Debit"] for x in j["lines"])
                   and any(x["Account"] >= 5000 and x["Credit"] for x in j["lines"]))
        if amount >= c.om:
            reasons.append("Individually significant")
        if missing:
            reasons.append("Missing approval")
        if manual and amount % c.multiple == 0:
            reasons.append("Round manual amount")
        if manual and late:
            reasons.append("Late manual posting " + j["Time"])
        if reclass:
            reasons.append("Expense credited against asset addition")
        unusual_source = j["Source"] not in {"Sales", "Purchases", "Bank", "Inventory", "Monthly", "Manual"}
        if (c.end - date).days <= c.days and (missing or reclass or late or unusual_source):
            reasons.append("Unusual close-period entry")
        if not reasons:
            continue
        follow = "Vouch to source documents and approval. Check business purpose and posting period."
        if manual or missing:
            follow = "Inspect approval history, supporting calculation or invoice and subsequent reversal."
        if reclass:
            follow = "Inspect vendor invoice, capitalization criteria, asset register and authorization log."
        yield [1, POTENTIAL if missing or reclass else REVIEW, j["Reference"], jid, date, amount,
               " | ".join(reasons + [j["Source"], j["Description"]]),
               "Assets and pretax income possibly overstated" if reclass else "",
               amount if reclass else None, follow]


def normalize(text):
    return re.sub(r"[^A-Z0-9]", "", str(text).upper())


def duplicate_test(c, purchases):
    suppliers = defaultdict(list)
    for t in purchases:
        suppliers[normalize(t["Supplier"])].append(t)
    flagged = set()
    for group in suppliers.values():
        ordered = sorted(group, key=lambda t: (t["Recognition date"], t["Voucher"]))
        for a, b in combinations(ordered, 2):
            same_ref = normalize(a["Invoice no."]) == normalize(b["Invoice no."])
            same_cost = a["Net cost"] == b["Net cost"]
            gap = abs((a["Invoice date"] - b["Invoice date"]).days)
            if not (same_ref or (same_cost and gap <= c.gap)):
                continue
            if b["Voucher"] in flagged:
                continue  # only one exposure for each possible additional posting
            flagged.add(b["Voucher"])
            reason = (f"{b['Supplier']} | {a['Invoice no.']} / {b['Invoice no.']} | "
                      f"invoice dates {a['Invoice date']} / {b['Invoice date']} | "
                      f"amounts {a['Net cost']} / {b['Net cost']}")
            for key in ("Order no.", "Receipt no."):
                if a[key] == b[key]:
                    reason += f" | shared {a[key]}"
            yield [2, POTENTIAL, a["Voucher"] + " / " + b["Voucher"], b["Journal ID"],
                   b["Recognition date"], b["Net cost"], reason, "Possible extra purchase or payment",
                   b["Net cost"] if same_cost else None,
                   "Compare original invoices, receiving slips, supplier credits and both bank clearings."]


def cutoff_tests(c, sales, purchases):
    for t in sales:
        rec, delivery = t["Recognition date"], t["Delivery date"]
        if (rec <= c.end) == (delivery <= c.end):
            continue
        direction = "overstated" if rec <= c.end else "understated"
        yield [3, POTENTIAL, t["Invoice"], t["Journal ID"], rec, t["Net sales"],
               f"{t['Customer']} | delivered {delivery} | recognized {rec} | {t['Delivery slip']}",
               "Sales and receivables potentially " + direction, t["Net sales"],
               "Verify signed delivery, customer acceptance, terms, credit notes and related inventory movement."]
    for t in purchases:
        rec, receipt = t["Recognition date"], t["Received date"]
        if receipt <= c.end < rec:
            yield [4, POTENTIAL, t["Voucher"], t["Journal ID"], rec, t["Net cost"],
                   f"{t['Supplier']} {t['Invoice no.']} | received {receipt} | booked {rec} | paid {t['Payment date']}",
                   "Liabilities potentially understated", t["Net cost"],
                   f"Inspect {t['Receipt no.']}, title terms, supplier statement, payment and December accruals."]


def sample(c, sales, findings):
    risky = {x[2] for x in findings if x[0] == 3}
    population = sorted((t for t in sales if t["Journal ID"]), key=lambda t: t["Invoice"])
    rest = []
    for t in population:
        reason = []
        if t["Net sales"] >= c.high:
            reason.append("High value")
        if t["Invoice"] in risky:
            reason.append("Cut-off risk")
        if reason:
            yield selection(t, "Targeted", " | ".join(reason))
        else:
            rest.append(t)
    n = min(len(rest), max(c.size, math.ceil(c.probability * len(rest))))
    for t in random.Random(c.seed).sample(rest, n):
        yield selection(t, "Residual random", f"Seed {c.seed} | without replacement from {len(rest)}")


def selection(t, status, reason):
    return [5, status, t["Invoice"], t["Journal ID"], t["Recognition date"], t["Net sales"],
            reason, "", None, f"Vouch order, price and {t['Delivery slip']}. Recalculate invoice."]


def write_csv(name, header, rows):
    with (OUT / name).open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.writer(stream)
        writer.writerow(header)
        writer.writerows(rows)


def run(export=True):
    c, journals, sales, purchases, fs = read_inputs(BOOK)
    results = [*journal_test(c, journals), *duplicate_test(c, purchases),
               *cutoff_tests(c, sales, purchases)]
    # Preserve both leads, but do not count a potentially duplicated receipt
    # as an additional missing liability until the supplier confirms it.
    repeated = {x[2].split(" / ")[-1] for x in results if x[0] == 2}
    for x in results:
        if x[0] == 4 and x[2] in repeated:
            x[8] = None
            x[6] += " | Resolve duplicate alert before quantifying"
    selections = list(sample(c, sales, results))
    counts = Counter(x[1] for x in selections)
    posted = sum(bool(t["Journal ID"]) for t in sales)
    focused = sum(any(abs((t[k] - c.end).days) <= c.days for k in
                      ("Invoice date", "Recognition date", "Delivery date")) for t in sales)
    lines = [
        "Northbank | Stage 3 | CAD | " + str(c.end),
        "PASS: required fields, journal balancing, opening balances, financial statement ties, register links and payment matching.",
        f"Ledger: {sum(len(j['lines']) for j in journals.values())} lines, {len(journals)} journals, "
        f"debits = credits = {sum(j['amount'] for j in journals.values()):,.2f}.",
        f"Sales {fs[5]:,.2f}, net income {fs[15]:,.2f}, assets {fs[23]:,.2f}.",
        f"Overall / significant {c.om}, performance {c.pm}, clearly trivial {c.trivial}. No small-item exclusion.",
        f"Window +/-{c.days} days, late from {c.late}:00, round multiple {c.multiple}, duplicate gap {c.gap} days.",
        f"1. {sum(j['Source'] != 'Opening' for j in journals.values())} non-opening journals, "
        f"{sum(j['Source'] != 'Opening' and j['amount'] >= c.om for j in journals.values())} significant, "
        f"{sum(x[1] == REVIEW for x in results)} review only.",
        f"2. {len(purchases)} vouchers screened across all suppliers.",
        f"3. {len(sales)} sales screened, {focused} within the close window.",
        f"4. {len(purchases)} purchases screened, {sum(t['Payment date'] > c.end for t in purchases)} paid after close.",
        f"5. {posted} posted sales, {counts['Targeted']} targeted, {counts['Residual random']} random "
        f"from {posted - counts['Targeted']} remaining (minimum {c.size}, seed {c.seed}, "
        f"high value {c.high}, inclusion {c.probability:.1%}).",
        "Random IDs: " + ", ".join(x[2] for x in selections if x[1] == "Residual random"),
        "Potential items by effect (CAD). No combined adjustment:"
    ]
    effects = defaultdict(list)
    for x in results:
        if x[1] == POTENTIAL:
            effects[x[7] or "Control issue"].append(x[8])
    for effect, amounts in effects.items():
        values = [v for v in amounts if v is not None]
        lines.append(f"{effect}: {len(amounts)} items, {sum(values):,.2f} quantified, {len(amounts)-len(values)} unquantified.")
    lines.append("Selections are not errors. Verify source evidence before concluding. No fraud determination or audit opinion.")
    if not export:
        return c, journals, sales, purchases, fs, results, selections
    OUT.mkdir(parents=True, exist_ok=True)
    write_csv("screening.csv", COLUMNS, results)
    write_csv("exceptions.csv", COLUMNS, [x for x in results if x[1] == POTENTIAL])
    write_csv("sample.csv", COLUMNS, selections)
    write_csv("procedures.csv", ["test", "risk", "assertions", "procedure"], c.rap)
    summary = "\n".join(lines)
    (OUT / "summary.txt").write_text(summary + "\n", encoding="utf-8")
    print(summary)
    return c, journals, sales, purchases, fs, results, selections


if __name__ == "__main__":
    try:
        run()
    except (ValueError, KeyError, OSError, TypeError) as exc:
        raise SystemExit(f"Run stopped. Disregard prior outputs. {exc}")
