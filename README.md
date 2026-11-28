# F&B Inventory Replenishment & Multi-Supplier Cost Optimization

This project is a practical inventory replenishment and supplier comparison model built for a 45-SKU fast-casual F&B operation. 

In day-to-day kitchen operations, ordering by habit usually leads to two problems: fresh ingredients expire early in the week, or high-demand items run out during busy weekends. At the same time, dry goods and packaging are often bought from nearby retail stores at higher prices instead of consolidated wholesale orders. I built this model using 12 weeks of historical usage data across 4 suppliers to make ordering decisions more structured and cost-effective.

![Dashboard Overview](images/dashboard_overview.png)

---

## Tools & Skills Used
* **Microsoft Excel:** Data modeling, dynamic formulas (`SUMIFS`, `AVERAGEIFS`, `STDEV.S`, `MINIFS`, `XLOOKUP`, `ROUNDUP`), and Conditional Formatting for reorder alerts.
* **Power BI:** Data cleaning with Power Query, Star Schema data modeling, custom DAX measures, interactive slicers, and category drill-down visuals.

---

## How the Model Works
1. **Dynamic Reorder Point (ROP) & Safety Stock:** Calculated average daily demand and weekly demand volatility (separating weekday vs. weekend spikes) to set a 95% service-level buffer and trigger automatic `ORDER NOW` alerts.
2. **ABC-XYZ Segmentation:** Grouped the 45 SKUs by annual spend (ABC — 80/15/5 rule) and demand stability (XYZ — Coefficient of Variation) to prioritize high-spend and unpredictable items.
3. **Multi-Supplier Price Comparison:** Compared quotes from 4 vendors (`SUP-01` Wholesale, `SUP-02` Cash & Carry, `SUP-03` Fresh Specialist, `SUP-04` Local Market) while enforcing a freshness rule: **supplier lead time must be $\le 50\%$ of the item's shelf life**.

---

## Key Findings
* **Net Annual Savings of $8,144 (3.13% cost reduction):** Out of a **$260,026** annual purchasing budget, switching 18 shelf-stable and packaging SKUs from cash-and-carry/retail vendors to wholesale consolidation (`SUP-01`) saves $9,520/year in gross material costs.
* **Intentional Speed-vs-Cost Trade-Off:** Drilling down into *Fresh Proteins* shows one deliberate cost increase—switching *Beef Brisket* (`SKU-003`, 5-day shelf life) from a 3-day wholesaler to a 1-day fresh supplier (`SUP-03`) adds $1,375/year in unit cost, but eliminates recurring weekend stockouts.
* **Immediate Reorder Alerts:** Flagged **3 SKUs** (*French Baguettes*, *Sweetened Condensed Milk*, and *Beef Brisket*) that had already dropped below their dynamic ROP thresholds.
* **Targeted Spoilage Control:** All **259.9 units** of 12-week expiration waste came from short-shelf-life categories (*Bakery & Dairy*: 153.0 units, *Fresh Protein*: 59.5 units, *Fresh Produce*: 47.4 units), confirming the need for separate ordering rules for fresh vs. dry stock.

---

## Project Structure
* `data/` — Raw CSV files (`sku_master.csv`, `supplier_price_list.csv`, `weekly_consumption.csv`).
* `excel/` — Complete Excel calculation workbook (`inventory_optimization_model.xlsx`).
* `power_bi/` — Interactive Power BI report file (`fnb_inventory_dashboard.pbix`).
* `images/` — Dashboard screenshots used in documentation.
* `DATA_DICTIONARY.md` — Column definitions and formula logic for all datasets.
