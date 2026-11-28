# Data Dictionary

This document describes the fields, data types, and calculation logic for all raw datasets (`/data`), the Excel optimization model (`/excel`), and the Power BI dashboard (`/power_bi`).

---

## 1. `data/sku_master.csv`
Master catalog of the 45 F&B raw materials and packaging items.

| Column Name | Data Type | Description | Example |
| :--- | :--- | :--- | :--- |
| `sku_id` | String (PK) | Unique identifier for each Stock Keeping Unit (`SKU-001` to `SKU-045`). | `SKU-001` |
| `sku_name` | String | Standardized name of the ingredient or packaging item. | `Pork Belly` |
| `category` | String | Product group (`Fresh Protein`, `Fresh Produce`, `Bakery & Dairy`, `Dry Goods`, `Packaging`). | `Fresh Protein` |
| `storage_type` | String | Required storage environment (`Chilled`, `Frozen`, `Ambient`). | `Chilled` |
| `uom` | String | Unit of Measure used for stock counts and ordering (`kg`, `unit`, `liter`, `pack`). | `kg` |
| `shelf_life_days` | Integer | Maximum usable shelf life in days before expiration. | `4` |
| `current_stock` | Float | Current physical inventory on hand at the time of evaluation. | `8.5` |
| `current_supplier_id` | String (FK) | Supplier ID currently used under legacy habit-based ordering. | `SUP-03` |

---

## 2. `data/supplier_price_list.csv`
Multi-supplier quotation table across 4 vendors (`SUP-01` Wholesale, `SUP-02` Cash & Carry, `SUP-03` Fresh Specialist, `SUP-04` Local Emergency Market).

| Column Name | Data Type | Description | Example |
| :--- | :--- | :--- | :--- |
| `price_id` | String (PK) | Unique identifier for each quotation line (`PRC-001` to `PRC-135`). | `PRC-002` |
| `supplier_id` | String | Vendor identifier (`SUP-01` through `SUP-04`). | `SUP-03` |
| `supplier_name` | String | Commercial name of the supplier. | `FreshValley Produce & Meat` |
| `sku_id` | String (FK) | Foreign key linking to `sku_master.csv`. | `SKU-001` |
| `unit_price` | Float ($) | Purchase price per single Unit of Measure (`uom`). | `8.60` |
| `lead_time_days` | Integer | Delivery lead time in days from order placement to receipt. | `1` |
| `moq` | Integer | Minimum Order Quantity required per purchase order. | `10` |
| `on_time_rate` | Float (0–1) | Historical on-time delivery reliability rate (e.g., `0.97` = 97%). | `0.97` |

---

## 3. `data/weekly_consumption.csv`
12-week historical usage, spoilage waste, and stockout logs (`2026-08-24` to `2026-11-09`).

| Column Name | Data Type | Description | Example |
| :--- | :--- | :--- | :--- |
| `log_id` | String (PK) | Unique log entry identifier (`LOG-0001` to `LOG-0540`). | `LOG-0001` |
| `week_start_date` | Date | Monday start date of the recorded week (`YYYY-MM-DD`). | `2026-08-24` |
| `sku_id` | String (FK) | Foreign key linking to `sku_master.csv`. | `SKU-001` |
| `weekday_usage` | Float | Quantity consumed from Monday to Thursday. | `13.5` |
| `weekend_usage` | Float | Quantity consumed during peak weekend days (Friday to Sunday). | `18.5` |
| `total_weekly_usage` | Float | Total weekly consumption (`weekday_usage + weekend_usage`). | `32.0` |
| `expired_waste_qty` | Float | Quantity discarded due to expiration during the week. | `1.5` |
| `stockout_days` | Integer | Number of days the item was out of stock during the week. | `0` |

---

## 4. `excel/inventory_optimization_model.xlsx` (`Replenishment_Model` Sheet)
Inherits the 8 base columns from `sku_master.csv` (`A:H`) and adds 19 calculated columns (`I:AA`) for replenishment control, ABC-XYZ classification, and supplier switching.

| Column Name | Formula / Calculation Logic | Business Purpose |
| :--- | :--- | :--- |
| `current_lead_time` | `SUMIFS` lookup on `sku_id` and `current_supplier_id` | Delivery lead time (days) from the current vendor. |
| `avg_weekly_usage` | `AVERAGEIFS` of `total_weekly_usage` over 12 weeks | Baseline weekly demand per SKU. |
| `avg_daily_usage` | `avg_weekly_usage / 7` | Average daily consumption across a 7-day operating week. |
| `weekly_std_dev` | `STDEV.S` of `total_weekly_usage` over 12 weeks | Measures demand volatility driven by weekend spikes. |
| `safety_stock` | `1.65 * (weekly_std_dev / SQRT(7)) * SQRT(current_lead_time)` | Buffer stock protecting against demand surges at a 95% service level ($Z = 1.65$). |
| `reorder_point` | `(avg_daily_usage * current_lead_time) + safety_stock` | Dynamic stock threshold (ROP) that triggers a replenishment order. |
| `order_status` | `IF(current_stock <= reorder_point, "ORDER NOW", "OK")` | Automated alert flag indicating immediate reorder need. |
| `suggested_order_qty` | `IF(order_status="ORDER NOW", ROUNDUP(reorder_point + avg_daily_usage*7 - current_stock, 0), 0)` | Recommended order quantity to cover lead time plus a 7-day operating cycle. |
| `current_unit_price` | `SUMIFS` lookup on `sku_id` and `current_supplier_id` | Unit price ($) paid to the current vendor. |
| `annual_spend` | `avg_weekly_usage * 52 * current_unit_price` | Estimated annual purchasing spend ($) per SKU. |
| `cum_spend_pct` | Running total of `annual_spend` divided by total budget | Cumulative spend share used for ABC Pareto classification. |
| `abc_class` | `A` ($\le 80\%$), `B` ($80\%–95\%$), `C` ($> 95\%$) | Spend-based priority tier following the 80/15/5 rule. |
| `cv_score` | `weekly_std_dev / avg_weekly_usage` | Coefficient of Variation measuring relative demand fluctuation. |
| `xyz_class` | `X` ($\le 0.06$), `Y` ($0.06–0.11$), `Z` ($> 0.11$) | Demand stability tier separating steady items (`X`) from erratic ones (`Z`). |
| `abc_xyz_segment` | `abc_class & xyz_class` | Combined 2-letter inventory control segment (e.g., `AX`, `AY`, `CZ`). |
| `optimal_unit_price` | `MINIFS` on `unit_price` where `lead_time_days <= shelf_life_days / 2` | Lowest unit price ($) from a vendor meeting the freshness lead-time rule. |
| `recommended_supplier_id` | `XLOOKUP` matching `sku_id` and `optimal_unit_price` | Vendor ID offering the optimal price within safe delivery lead time. |
| `supplier_action` | `IF(recommended_supplier_id = current_supplier_id, "Keep Current", "Switch to " & recommended_supplier_id)` | Actionable sourcing recommendation per SKU. |
| `annual_cost_savings` | `(current_unit_price - optimal_unit_price) * avg_weekly_usage * 52` | Projected annual cost savings ($) or speed-vs-cost trade-off per SKU. |

---

## 5. `power_bi/fnb_inventory_dashboard.pbix` (`_Measures`)
Custom DAX measures built for executive KPI cards and cross-filtering visuals.

| Measure Name | DAX Formula | Description |
| :--- | :--- | :--- |
| `Total Annual Spend` | `SUM(Replenishment_Model[annual_spend])` | Total annual material purchasing budget (`$260,026`). |
| `Net Annual Savings` | `SUM(Replenishment_Model[annual_cost_savings])` | Net annual cost reduction after supplier optimization (`$8,144`). |
| `Cost Saving %` | `DIVIDE([Net Annual Savings], [Total Annual Spend], 0)` | Percentage reduction in total annual material spend (`3.13%`). |
| `SKUs to Reorder` | `CALCULATE(COUNTROWS(Replenishment_Model), Replenishment_Model[order_status] = "ORDER NOW")` | Count of SKUs currently at or below their ROP threshold (`3`). |
| `Total Waste Qty (12W)` | `SUM(Weekly_Consumption[expired_waste_qty])` | Total units discarded due to shelf-life expiration over 12 weeks (`259.9`). |
| `Total Stockout Days (12W)` | `SUM(Weekly_Consumption[stockout_days])` | Total stockout days recorded across all SKUs over 12 weeks. |
