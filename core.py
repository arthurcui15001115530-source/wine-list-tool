"""Core logic: import inventory, price by cost multiplier, export wine list."""
from collections import defaultdict
from dataclasses import dataclass

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font

CATEGORIES = ["Sparkling", "White", "Red", "Rose", "Dessert", "Other"]

# Chinese inventory headers / categories are accepted alongside English,
# so a sommelier can feed the spreadsheet they already keep.
HEADER_ALIASES = {
    "name": ["name", "wine", "酒名", "名称", "葡萄酒", "品名"],
    "category": ["category", "type", "类别", "类型", "分类"],
    "vintage": ["vintage", "year", "年份", "年份/年"],
    "region": ["region", "origin", "产区", "产地", "国家/产区"],
    "cost": ["cost", "成本", "成本价", "进价", "采购价"],
    "stock": ["stock", "inventory", "库存", "数量", "瓶数"],
}
CATEGORY_ALIASES = {
    "起泡": "Sparkling", "起泡酒": "Sparkling", "香槟": "Sparkling",
    "白": "White", "白葡萄酒": "White", "干白": "White",
    "红": "Red", "红葡萄酒": "Red", "干红": "Red",
    "桃红": "Rose", "桃红葡萄酒": "Rose", "粉红": "Rose",
    "甜": "Dessert", "甜酒": "Dessert", "甜葡萄酒": "Dessert",
    "sparkling": "Sparkling", "white": "White", "red": "Red",
    "rose": "Rose", "rosé": "Rose", "dessert": "Dessert",
}


def normalise_category(value):
    text = str(value or "Other").strip()
    return CATEGORY_ALIASES.get(text.lower(), CATEGORY_ALIASES.get(text, text if text in CATEGORIES else "Other"))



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
    idx = {}
    for field, aliases in HEADER_ALIASES.items():
        for alias in aliases:
            if alias in header:
                idx[field] = header.index(alias)
                break
    if "name" not in idx or "cost" not in idx:
        raise ValueError("Inventory needs name/酒名 and cost/成本 columns")
    wines = []
    for row in rows[1:]:
        if not row[idx["name"]]:
            continue
        wines.append(Wine(
            name=str(row[idx["name"]]),
            category=normalise_category(row[idx["category"]] if "category" in idx else "Other"),
            vintage=str(row[idx["vintage"]] or "") if "vintage" in idx else "",
            region=str(row[idx["region"]] or "") if "region" in idx else "",
            cost=float(row[idx["cost"]] or 0),
            stock=int(row[idx["stock"]] or 0) if "stock" in idx else 0,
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
    wb.save(str(path))
    return path


def export_pdf(wines, path, multiplier=2.5, currency="CNY", title="Wine List"):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas

    # Embed a system CJK font when one is available so Chinese wine
    # names render everywhere; fall back to reportlab's built-in
    # STSong-Light, then Helvetica for Latin-only lists.
    import os
    from reportlab.pdfbase import pdfmetrics
    body_font = "Helvetica"
    for font_path in (
        os.environ.get("WINE_LIST_FONT", ""),
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "C:/Windows/Fonts/msyh.ttc",
    ):
        if os.path.exists(font_path):
            try:
                from reportlab.pdfbase.ttfonts import TTFont
                pdfmetrics.registerFont(TTFont("CJK", font_path, subfontIndex=0))
                body_font = "CJK"
                break
            except Exception:
                pass
    if body_font == "Helvetica":
        try:
            from reportlab.pdfbase.cidfonts import UnicodeCIDFont
            pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
            body_font = "STSong-Light"
        except Exception:
            pass
    c = canvas.Canvas(str(path), pagesize=A4)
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
        c.setFont(body_font, 10)
        for w in items:
            if y < 20 * mm:
                new_page()
                c.setFont(body_font, 10)
            label = f"{w.name} {w.vintage}  ({w.region})"
            c.drawString(20 * mm, y, label[:70])
            c.drawRightString(width - 20 * mm, y,
                              f"{currency} {w.bottle_price(multiplier=multiplier)}")
            y -= 6 * mm
        y -= 6 * mm
    c.save()
    return path
