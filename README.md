# Quarter 1 Executive Sales & Profit Margin Summary

An executive-ready financial analysis and reporting project built in **Microsoft Excel** to evaluate year-over-year (YoY) Quarter 1 sales performance (**2022 vs. 2023**) across 245 product transactions. Raw sales records were cleaned, structured, and modeled to deliver clear monthly and quarterly comparisons for business decision-making.

---

## Executive Highlights

* **Overall Q1 Sales Growth:** Increased by **+37.32%** year-over-year, rising from **$330,500** in Q1 2022 to **$453,830** in Q1 2023.
* **Strongest Month-over-Month Growth:** March saw the largest surge at **+42.68%** ($115,460 in 2022 to $164,740 in 2023), followed closely by January at **+41.30%** ($101,595 to $143,555) and February at **+28.29%** ($113,445 to $145,535).
* **Automated Order & Tax Rules:** Standardizes order revenue calculations and flags applicable **5% tax** on orders exceeding **$2,000**.

---

## Monthly & Quarterly Performance Breakdown

| Period | Q1 2022 | Q1 2023 | YoY % Difference |
| :--- | :---: | :---: | :---: |
| **January** | $101,595 | $143,555 | **+41.30%** |
| **February** | $113,445 | $145,535 | **+28.29%** |
| **March** | $115,460 | $164,740 | **+42.68%** |
| **Total Q1 Sales** | **$330,500** | **$453,830** | **+37.32%** |

---

## Methodology & Excel Techniques Used

1. **Data Cleaning & Organization**
   * Standardized product titles from all-caps to title case using `PROPER`, then converted formula outputs via **Paste Values** before removing redundant columns.
   * Extracted temporal dimensions (`MONTH` and `YEAR`) from transaction order dates across rows `2` to `246`.
   * Sorted transaction records chronologically (`Oldest to Newest` by Order Date) while isolating summary tables.

2. **Financial & Conditional Formulas**
   * **Order Value:** Multiplied retail price by order quantity to compute line-item sales totals.
   * **Conditional Tax Logic:** Applied `=IF(P2>2000, P2*5%, 0)` to calculate a 5% tax only on qualifying orders above $2,000.
   * **Multi-Criteria Aggregation & Variance:** Used `SUMIFS` with locked cell references (`$`) to aggregate 2022 and 2023 totals by month and quarter, paired with percentage change formulas `(Current - Prior) / Prior`.

3. **Executive Readability & Layout**
   * Formatted section headers with `Merge & Center`, `Wrap Text`, `Format Painter`, and intentional color hierarchy.
   * Hid non-essential columns and configured `Freeze Panes` so key headers and summary rows stay anchored while scrolling.

---

## Tools & Skills Demonstrated

* **Software:** Microsoft Excel
* **Core Competencies:** Data Cleaning & Preprocessing, Financial & Variance Analysis, Conditional & Aggregation Formulas (`SUMIFS`, `IF`, `PROPER`, `MONTH`, `YEAR`), Executive Reporting & Worksheet Design
