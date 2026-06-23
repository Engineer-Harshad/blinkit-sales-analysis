# Blinkit Sales & Inventory Analysis (Excel Dashboard)

An end-to-end sales, customer satisfaction, and inventory analysis for Blinkit, built entirely in MS Excel using pivot tables and an interactive 3-page dashboard with cross-filtering slicers.

## Business Problem

Blinkit needed visibility into sales performance, customer satisfaction, and inventory distribution across its outlet network, to identify concrete opportunities for optimization. This project analyzes 8,523 transaction-level records covering item attributes (fat content, type, weight, visibility) and outlet attributes (location, size, type, establishment year), using KPIs and pivot-driven visualizations built entirely in MS Excel.

**Key Performance Indicators**
- **Total Sales**: overall revenue generated from all items sold
- **Average Sales**: average revenue per sale
- **Number of Items**: total count of items sold
- **Average Rating**: average customer rating across items sold

**Analysis Breakdown**

Each KPI is examined across the same 7 business dimensions:
1. By Fat Content
2. By Item Type
3. By Fat Content within Outlet
4. By Outlet Establishment Year
5. By Outlet Size
6. By Outlet Location
7. By Outlet Type

This set of 7 breakdowns was built out fully for 3 of the 4 KPIs (Total Sales, Average Sales, Number of Items), each getting its own dashboard page. Average Rating was analyzed across all 7 dimensions too, but the variance was under 0.05 points almost everywhere tested, so it didn't need a dedicated chart page. Why, and what was done instead, is explained in [Methodology](#methodology).

## Dashboard

### Total Sales
![Total Sales Dashboard](screenshots/total_sales.png)

### Average Sales
![Average Sales Dashboard](screenshots/avg_sales.png)

### Number of Items
![Number of Items Dashboard](screenshots/no_of_items.png)

Each page shares the same filter panel (Outlet Size, Outlet Location, Item Type), independently scoped, filtering one page never changes the numbers on another.

Note: GitHub can't render interactive Excel features. Download dashboard/blinkit-data-analysis.xlsx and open in Excel to use the slicers yourself, the screenshots above are static snapshots of the same dashboard.

## Key Insights

**1. More sales usually just means more transactions, not higher prices.**
For fat content, outlet size, outlet location, and outlet type, the % of total sales and the % of total items are almost identical (see table below). That means these categories aren't priced differently, they just have more or fewer transactions. The Average Sales numbers confirm this too, staying close to $139 to $143 everywhere.

| Category | % of Total Sales | % of Total Items |
|---|---|---|
| Low Fat vs Regular | 64.6% / 35.4% | 64.7% / 35.3% |
| Outlet Size (High/Medium/Small) | 20.7% / 42.3% / 37.0% | 20.6% / 42.6% / 36.8% |
| Outlet Location (Tier 1/2/3) | 28.0% / 32.7% / 39.3% | 28.0% / 32.7% / 39.3% |
| Outlet Type (Grocery/Type2/Type3/Type1) | 12.6% / 10.9% / 10.9% / 65.5% | 12.7% / 10.9% / 11.0% / 65.4% |

**2. Item Type is the one exception, this is where price actually changes.**
Item Type is the one exception, where price does shift. Average Sales per item ranges from $126.38 (Baking Goods) to $149.42 (Household), that's an 18% difference, much bigger than the $139 to $143 range seen everywhere else. Also, Fruits & Vegetables ($178.1K) and Snack Foods ($175.4K) bring in the most total money, while Seafood ($9.1K) and Breakfast ($15.6K) bring in the least, an 18 times difference between the highest and lowest.

**3. "High" size outlets aren't actually performing the best, despite the name.**
"High" size outlets sell the least of the three size tiers, despite the name suggesting otherwise, only 20.7% of total sales, $249.0K. "Medium" size outlets sell the most (42.3%, $507.9K). Why? Because High outlets simply stock fewer items (1,753 items) compared to Medium outlets (3,631 items). It's not about price, prices are the same everywhere, it's about how much stock each outlet is carrying. So "High" seems to describe the outlet's physical size, not how much it actually sells or stocks.

**4. Tier 3 areas sell more than Tier 1, which is the opposite of what you'd expect.**
Tier 1 is typically assumed to be the strongest-performing tier, but here Tier 3 leads instead, bringing in 39.3% of total sales versus Tier 1's 28.0%, about 40% more. Same reason as before, it's not about pricing, it's about more transactions happening in Tier 3. This is worth digging into: maybe there are more stores in Tier 3, less competition there, or people buy in bigger batches.

**5. Outlets that opened in 2018 are an unusual spike, but only in volume, not price.**
Outlets established in 2018 generated $204.5K in sales and had 1,463 item records, both way higher than nearby years (which sit around $129K-$133K and 555-932 items). But the average sale price in 2018 was actually $139.80, one of the lowest in the whole dataset. So the spike isn't because items were priced higher in 2018, it's simply because there were a lot more transactions that year. This is probably tied to several new stores opening that year, worth confirming with the business.

**6. Customer ratings stay almost the same everywhere, except for a small difference by item type.**
No matter the fat content, outlet age, outlet size, outlet location, or outlet type, the average rating barely moves, it stays close to 3.97 out of 5, with only a 0.03 to 0.05 point difference at most. The one place it shifts a bit more is item type, ratings range from 3.88 (Breads) to 4.02 (Meat), about a 0.14 point difference. That's still a small gap on a 1-5 scale, but it's the only place where rating actually changes a little.

## Recommendations

- **Focus on Item Type, not outlet details, when trying to grow revenue.** Item type is the only thing in this data that actually changes price, so working on which products to stock and promote will help more than changing anything about outlet location or size.
- **Look into why "High" size outlets are under-stocked.** If outlet size doesn't match how much they're actually selling, that's something the business can fix by simply stocking more items there.
- **Ask the business what happened in 2018.** The sudden jump in sales and items that year is likely linked to new store openings. If that's true, it might be worth repeating that strategy.
- **Treat Tier 3 locations as important, not secondary.** They're already outperforming Tier 1 in both sales and item count, so they deserve more attention, not less.
- **Don't try to fix ratings by outlet type or location, it won't help much.** Since ratings barely change across outlets, any effort to improve customer satisfaction should instead target specific low-rated item categories like Breads, Soft Drinks, and Starchy Foods.


## Methodology

**Data cleaning**: The raw dataset had inconsistent category labels in `Item Fat Content` (`LF`, `low fat`, `reg` alongside `Low Fat` and `Regular`). These were standardized to two consistent categories. A `Sr. No.` index column was added to support count-based pivot calculations.

**Pivot tables**: All 28 pivot tables (7 breakdowns × 4 KPIs) live on a dedicated `Sheet Design` tab inside the workbook, organized in a grid by KPI block, so any number on any dashboard chart can be traced back to its source table. This tab isn't included as an image here since it's a dense reference grid, not a visual; open the workbook directly to inspect it.

**Why Average Rating has no dedicated dashboard page**: all 7 breakdowns were built and checked first. The variance was consistently under 0.05 points across fat content, outlet age, outlet size, outlet location, and outlet type, too small to produce a chart that shows anything beyond noise. Building a page anyway, just for symmetry with the other 3 KPIs, would have added clutter without insight, so it was deliberately left out.

**A note on "Average Sales"**: there's no quantity column in this dataset, each row is just one sale record. So Average Sales means "average revenue per record" (Total Sales ÷ 8,523 records), not "average price per unit sold." Price per unit cannot be calculated here, since there's no way to know how many units were in each sale record.

## Repository Structure

```
blinkit-sales-analysis/
├── README.md
├── data/
│   └── raw_data.xlsx              # original, unmodified dataset
├── dashboard/
│   └── blinkit-data-analysis.xlsx    # cleaned data + pivot tables + 3 dashboard pages, all in one workbook
└── screenshots/
    ├── total_sales.png
    ├── avg_sales.png
    └── no_of_items.png
```

## Tools Used

MS Excel: PivotTables, PivotCharts, Slicers, Report Connections, GETPIVOTDATA

## About This Project

Built as a portfolio project to demonstrate end-to-end Excel-based analysis: data cleaning, pivot table design, multi-page dashboard construction, and insight generation from raw transactional data.
