"""Command line interface."""
import argparse

from .core import export_excel, export_pdf, load_inventory


def main():
    p = argparse.ArgumentParser(description="Generate a wine list from inventory Excel")
    p.add_argument("inventory", help="Inventory .xlsx (name, category, vintage, region, cost, stock)")
    p.add_argument("--multiplier", type=float, default=2.5, help="Cost multiplier (default 2.5)")
    p.add_argument("--currency", default="CNY")
    p.add_argument("--pdf", default="wine-list.pdf")
    p.add_argument("--excel", default="wine-list.xlsx")
    args = p.parse_args()
    wines = load_inventory(args.inventory)
    print(f"Loaded {len(wines)} wines")
    export_pdf(wines, args.pdf, multiplier=args.multiplier, currency=args.currency)
    export_excel(wines, args.excel, multiplier=args.multiplier, currency=args.currency)
    print(f"Wrote {args.pdf} and {args.excel}")


if __name__ == "__main__":
    main()
