# Wine List Tool / 酒单工具

Generate a restaurant wine list (PDF + Excel) from an inventory spreadsheet,
with cost-multiplier pricing. Built by a sommelier, for sommeliers.

从库存 Excel 自动生成餐厅酒单（PDF + Excel），按成本倍数定价。
侍酒师做的工具，给侍酒师用。

## Features / 功能

- Import inventory from Excel （导入库存 Excel）
- Group wines by category: Sparkling, White, Red, Rose, Dessert
  （按类别分组：起泡、白、红、桃红、甜酒）
- Pricing: bottle = cost x multiplier (default 2.5; cost over 3000 uses 2.0),
  glass = bottle / 5 （定价：整瓶 = 成本 x 倍数，杯卖 = 整瓶 / 5)
- Out-of-stock wines are excluded automatically （自动排除零库存）
- Export guest-ready PDF and Excel （导出客人版 PDF 和 Excel）

## Quick start / 快速开始

```bash
pip install -r requirements.txt
python -m wine_list_tool.cli examples/inventory.xlsx --multiplier 2.5
```

This writes `wine-list.pdf` and `wine-list.xlsx`.

## Inventory format / 库存格式

| name | category | vintage | region | cost | stock |
|------|----------|---------|--------|------|-------|
| Example Bordeaux Rouge | Red | 2019 | Bordeaux, France | 180 | 12 |

See `examples/inventory.xlsx` (fictional sample data).

## Roadmap

- [ ] Theme lists (old vines, biodynamic, single vineyard)
- [ ] Chinese/English bilingual output
- [ ] Sommelier pairing notes per dish

## License

MIT
