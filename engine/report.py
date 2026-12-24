"""Build the working papers from the validated audit run."""
from collections import defaultdict
from decimal import Decimal
from pathlib import Path
import json
import os
import shutil
import subprocess
import tempfile
import warnings

from PIL import Image, ImageDraw, ImageFont
from openpyxl import load_workbook

from audit import ROOT, POTENTIAL, run
from inputs import require

DEST = ROOT
LABELS = ["Journal entries", "Duplicate invoices", "Revenue cut-off", "Unrecorded liabilities"]


def snapshot():
    c, journals, sales, purchases, fs, results, draw = run(export=False)
    leads = [x for x in results if x[1] == POTENTIAL]
    invoices = {t["Invoice"]: t for t in sales if t["Journal ID"]}
    rows = [[x[2], invoices[x[2]]["Customer"], x[4], x[5], x[1], x[6]] for x in draw]
    targeted = [x for x in rows if x[4] == "Targeted"]
    random_rows = rows[len(targeted):]
    require(len(set(x[0] for x in rows)) == len(rows), "Overlapping sample")
    evidence = {t["Invoice"]: t["Delivery slip"] for t in sales}
    vouchers = {t["Voucher"]: t for t in purchases}
    for test, _, ref, *_ in leads:
        if test in (2, 4):
            voucher = vouchers[ref.split(" / ")[-1]]
            evidence[ref] = f"{voucher['Invoice no.']}, {voucher['Receipt no.']}"
    detail = {}
    sales_index = {t["Invoice"]: t for t in sales}
    for test, _, ref, jid, date, *_ in leads:
        if test == 1:
            j = journals[jid]
            detail[ref] = [date.strftime("%d %b %Y"), j["Time"], j["Approval"] or "Missing"]
        elif test == 2:
            v = vouchers[ref.split(" / ")[-1]]
            detail[ref] = [v["Supplier"], v["Invoice no."], v["Receipt no."]]
        else:
            t = sales_index[ref] if test == 3 else vouchers[ref]
            received = t["Delivery date" if test == 3 else "Received date"]
            detail[ref] = [t["Customer" if test == 3 else "Supplier"],
                           received.strftime("%d %b %Y"), date.strftime("%d %b %Y")]
    amounts = defaultdict(list)
    for x in leads:
        label = ["Improper capitalization" if x[8] else "Approval concern", "Duplicate supplier invoices",
                 "Premature revenue" if x[4] <= c.end else "Unrecorded revenue", "Unrecorded liabilities"][x[0]-1]
        amounts[label].append(x[8])
    categories = [[k, len(v), sum(v) if None not in v else None] for k, v in amounts.items()]
    selected_ids = {r[0] for r in rows}
    omitted = [key for key in sorted(invoices) if key not in selected_ids]
    categories.sort(key=lambda item: item[2] or 0, reverse=True)
    volume = [sum(j["Source"] != "Opening" for j in journals.values()), len(purchases), len(sales), len(purchases)]
    return dict(detail=detail, evidence=evidence, omitted=omitted, high_count=sum(t["Net sales"] >= c.high for t in invoices.values()),
                cfg=vars(c), labels=LABELS, leads=leads, categories=categories, rows=rows,
                total=fs[5], posted=len(invoices), selected=sum(x[3] for x in rows),
                nt=len(targeted), nr=len(random_rows), target=sum(x[3] for x in targeted),
                random=sum(x[3] for x in random_rows), volume=volume,
                subsequent=sum(t["Payment date"] > c.end for t in purchases),
                significant=sum(j["Source"] != "Opening" and j["amount"] >= c.om for j in journals.values()),
                manual=sum(j["Source"]=="Manual" for j in journals.values()),
                line_count=sum(len(j["lines"]) for j in journals.values()))


def dashboard(d, path):
    """Render the same populations and gross amounts as the executive summary."""
    navy, teal, muted, rule = "#102B45", "#00786F", "#476477", "#DBE6EB"
    image = Image.new("RGB", (1800, 1080), "white")
    canvas = ImageDraw.Draw(image)
    fonts = Path(os.getenv("WINDIR", "C:/Windows")) / "Fonts"

    def label(x, y, text, size=30, color=navy, bold=False, right=False):
        font = ImageFont.truetype(str(fonts / ("calibrib.ttf" if bold else "calibri.ttf")), size)
        canvas.text((x, y), str(text), fill=color, font=font, anchor="rm" if right else "lm")

    def divider(y):
        canvas.line((80, y, 1720, y), fill=rule, width=2)

    # Small ledger mark, then a single reading order from scope to follow-up.
    for i, height in enumerate((18, 30, 44)):
        canvas.rectangle((82+i*16, 86-height, 92+i*16, 86), fill=teal if i==2 else navy)
    label(148, 67, "NORTHBANK PACK SUPPLY INC.", 27, navy, True)
    label(1720, 67, d["cfg"]["end"].strftime("%d %B %Y") + "    /    CAD    /    ASPE", 26, muted, True, True)
    label(77, 175, "Audit testing overview", 86, navy, True)
    label(1720, 181, "Fictional Ontario wholesaler", 30, muted, False, True)
    divider(247)
    metrics = [("Potential exceptions", len(d["leads"])),
               ("Overall materiality", f"${d['cfg']['om']:,.2f}"),
               ("Invoices selected", f"{len(d['rows'])} of {d['posted']}"),
               ("Sales value selected", f"{d['selected']/d['total']:.1%}")]
    for i, (x, (name, value)) in enumerate(zip([80, 495, 958, 1370], metrics)):
        label(x, 306, name, 29, muted, True)
        label(x-3, 381, value, 75, teal if not i else navy, True)
    divider(464)
    label(80, 527, "Potential misstatements", 42, navy, True)
    label(1080, 530, "CAD", 24, muted, True, True)
    top = max([v or 0 for _, _, v in d["categories"]] + [1])
    for i, (name, count, value) in enumerate(d["categories"]):
        y = 616 + i*min(74, 370//max(1, len(d["categories"])))
        label(80, y, name, 29)
        canvas.rounded_rectangle((453, y-12, 873, y+12), 4, fill="#EDF3F6")
        if value:
            canvas.rounded_rectangle((453, y-12, 453+int(420*value/top), y+12), 4, fill=teal)
        label(1080, y, f"${value:,.2f}" if value else "Review", 31, navy, True, True)
    canvas.rounded_rectangle((1150, 500, 1720, 961), radius=18, fill="#F0F6F7")
    label(1190, 555, "Records screened", 36, navy, True)
    for i,(name, count) in enumerate(zip(["Journal entries", "Sales records", "Purchase records"],
                                        [d["volume"][0],d["volume"][2],d["volume"][1]])):
        label(1190, 630+58*i, name, 29)
        label(1678, 630+58*i, count, 34, teal, True, True)
    canvas.line((1190, 796, 1680, 796), fill="#CEDFE2", width=2)
    label(1190, 851, f"{d['nt']} targeted  /  {d['nr']} random", 33, navy, True)
    label(1190, 907, "Invoice vouching pending", 27, muted)
    divider(992)
    label(80, 1036, "NEXT STEP", 25, teal, True)
    label(264, 1036, f"Vouch all {d['posted']} posted invoices. The {len(d['omitted'])} outside the selection total ${d['total']-d['selected']:,.2f}.", 29, navy)
    image.save(path)


def publish(source):
    # On Windows a move preserves the private work directory's permissions.
    # Create the replacement beside the final file so it inherits the folder ACL.
    with tempfile.NamedTemporaryFile(dir=DEST, suffix=".tmp", delete=False) as staging:
        staged = Path(staging.name)
    try:
        shutil.copyfile(source, staged)
        os.replace(staged, DEST / source.name)
    finally:
        staged.unlink(missing_ok=True)


def build():
    data = snapshot()
    DEST.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=DEST) as work:
        path = Path(work)
        node = os.environ.get("AUDIT_NODE") or shutil.which("node")
        if not node:
            raise RuntimeError("Node.js is required for the Excel export.")
        payload = json.dumps(data, default=lambda x: float(x) if isinstance(x, Decimal) else str(x))
        export = subprocess.run([node, str(Path(__file__).with_suffix(".mjs").resolve())],
                                cwd=path, input=payload.encode(), capture_output=True)
        if export.returncode:
            raise RuntimeError(export.stderr.decode(errors="replace")[-1500:])
        dashboard(data, path / "Dashboard.png")
        # Read only. Excel renders the data bar extension, which openpyxl skips.
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore", message="(Unknown|Conditional Formatting) extension is not supported.*")
            wb = load_workbook(path / "Audit Report.xlsx", data_only=True)
        require(len(wb.sheetnames) == 5 and not any(cell.data_type == "e" for tab in wb
                for row in tab for cell in row), "Report export validation failed")
        require(abs(next(row[7] for row in wb["Audit Planning"].values if row[1] == "Overall materiality") - float(data["cfg"]["om"])) < .005,
                "Materiality formula mismatch")
        sample_rows = [(r[1], r[8]) for r in wb["Audit Sampling"].values if isinstance(r[8], (int, float)) and r[3]]
        require({r[0] for r in sample_rows} == {r[0] for r in data["rows"]} and
                len(sample_rows) == len(data["rows"]) and
                abs(sum(r[1] for r in sample_rows) - float(data["selected"])) < .005,
                "Selection export mismatch")
        refs = {r[1] for r in wb["Audit Findings"].values}
        require(all(x[2] in refs for x in data["leads"]), "Missing finding")
        for name in ("Audit Report.xlsx", "Dashboard.png"):
            publish(path / name)
    print("Report and dashboard saved in", DEST)


if __name__ == "__main__":
    build()
