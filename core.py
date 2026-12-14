"""Core logic: import inventory, price by cost multiplier, export wine list."""
from collections import defaultdict
from dataclasses import dataclass

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font

CATEGORIES = ["Sparkling", "White", "Red", "Rose", "Dessert", "Other"]


@dataclass
class Wine:
    name: str
    category: str
    vintage: str
    region: str
    cost: float
    stock: int

    def bottle_price(self, multiplier=2.5, high_cost_threshold=3000, high_multiplier=2.0):
        m = high_multiplier if self.cost > high_cost_threshold else multiplier
        return round(self.cost * m)

    def glass_price(self, **kw):
        return round(self.bottle_price(**kw) / 5)


def load_inventory(path):
    """Load inventory Excel. Columns: name, category, vintage, region, cost, stock."""
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = [str(h).strip().lower() for h in rows[0]]
    idx = {h: i for i, h in enumerate(header)}
    wines = []
    for row in rows[1:]:
        if not row[idx["name"]]:
            continue
        wines.append(Wine(
            name=str(row[idx["name"]]),
            category=str(row[idx.get("category", 1)] or "Other"),
            vintage=str(row[idx.get("vintage", 2)] or ""),
            region=str(row[idx.get("region", 3)] or ""),
            cost=float(row[idx["cost"]] or 0),
            stock=int(row[idx.get("stock", 5)] or 0),
        ))
    return wines


def group_by_category(wines, in_stock_only=True):
    groups = defaultdict(list)
    for w in wines:
        if in_stock_only and w.stock <= 0:
            continue
        cat = w.category if w.category in CATEGORIES else "Other"
        groups[cat].append(w)
    return {c: sorted(groups[c], key=lambda w: w.cost) for c in CATEGORIES if groups[c]}


def export_excel(wines, path, multiplier=2.5, currency="CNY"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Wine List"
    ws.append(["Wine List"])
    ws["A1"].font = Font(size=16, bold=True)
    for cat, items in group_by_category(wines).items():
        ws.append([])
        ws.append([cat])
        ws.cell(row=ws.max_row, column=1).font = Font(size=13, bold=True)
        ws.append(["Wine", "Vintage", "Region", f"Bottle ({currency})", f"Glass ({currency})"])
        for w in items:
            ws.append([w.name, w.vintage, w.region,
                       w.bottle_price(multiplier=multiplier),
                       w.glass_price(multiplier=multiplier)])
    ws.column_dimensions["A"].width = 42
    for col in "BCDE":
        ws.column_dimensions[col].width = 16
    wb.save(path)
    return path


def export_pdf(wines, path, multiplier=2.5, currency="CNY", title="Wine List"):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(path, pagesize=A4)
    width, height = A4
    y = height - 25 * mm

    def new_page():
        nonlocal y
        c.showPage()
        y = height - 25 * mm

    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(width / 2, y, title)
    y -= 14 * mm
    for cat, items in group_by_category(wines).items():
        if y < 35 * mm:
            new_page()
        c.setFont("Helvetica-Bold", 14)
        c.drawString(20 * mm, y, cat)
        y -= 8 * mm
        c.setFont("Helvetica", 10)
        for w in items:
            if y < 20 * mm:
                new_page()
                c.setFont("Helvetica", 10)
            label = f"{w.name} {w.vintage}  ({w.region})"
            c.drawString(20 * mm, y, label[:70])
            c.drawRightString(width - 20 * mm, y,
                              f"{currency} {w.bottle_price(multiplier=multiplier)}")
            y -= 6 * mm
        y -= 6 * mm
    c.save()
    return path
