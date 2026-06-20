# Sales Performance Dashboard
An Excel project that cleans data, calculates business KPIs, tracks sales performance, and uses a what-if control panel to simulate future revenue and profit scenarios.

# Data Cleaning & Analysis Summary

## 1. Convert Dataset to Table
Select entire sheet, then `Ctrl + T`.

## 2. Remove Duplicate Values
Select a cell and go to the **Data** tab. Select **Remove Duplicates**, then ensure **My data has headers** is checked along with all columns.

## 3. Identify and Update Duplicate OrderIDs
Select column A, then **Conditional Formatting → Highlight Cell Rules → Duplicate Values**.

`ORD-2023-521818` was duplicated across two different transactions. The second order was renamed to `ORD-2023-521818-2` to maintain both records while keeping a unique naming format.

## 4. Fix Data Types

| Column | Data Type |
|---|---|
| OrderDate | Date |
| RequiredDate | Date |
| UnitCost | Number |
| UnitPrice | Number |
| DiscountPct | Percentage |
| Quantity | Number (remove decimal) |

## 5. Handling Missing Values
- **Missing City** values were replaced using the most frequently occurring city within the same country.
- **Missing Channel** values were replaced using the most common channel within the same country.
- **Missing Salesperson** values were replaced using the most common salesperson within the same Country and Channel combination.

## 6. Flag and Correct Suspicious UnitPrice Values

**Step 1 — Check for negative values and flag:**
```excel
=IF([@UnitPrice]<0,"Review","Ok")
```

**Step 2 — Fix by making values absolute:**
```excel
=ABS([@UnitPrice])
```

**Discount percentage cap:**
```excel
=IF([@DiscountPct]>30,30,[@DiscountPct])
```

## 7. Ensure RequiredDate is Not Earlier Than OrderDate
```excel
=IF(C2<B2,B2+16,C2)
```
*Assumption: median lead time is 16 days.*

## 8. Lead Time (Days)
Using the corrected RequiredDate column:
```excel
=R2-B2
```

## 9. Financial Calculations

**Gross Revenue:**
```excel
=[@[UnitPrice Correct]]*[@Quantity]*(1-[@[DiscountPct Correct]])
```

**Cost of Goods:**
```excel
=[@UnitCost]*[@Quantity]
```

**Gross Profit:**
```excel
=[@GrossRevenue]-[@CostOfGoods]
```

**Margin %:**
```excel
=IF([@GrossRevenue]=0,0,[@GrossProfit]/[@GrossRevenue])
```

## 10. Standardized Dimensions (Based on Order Date)

**By Month:**
```excel
=TEXT(B2,"mmm-yyyy")
```

**By Quarter:**
```excel
="Q"&ROUNDUP(MONTH(B2)/3,0)&"-"&YEAR(B2)
```

**Region Hierarchy (Region → Country → City):**
```excel
=CONCATENATE(D2,",",E2,",",F2)
```

**ProductCategory → PriceBand (Low/Medium/High via quantiles):**
```excel
=IF(P2<=PERCENTILE.INC($P$2:$P$633,0.25),"Low",IF(P2<=PERCENTILE.INC($P$2:$P$633,0.75),"Medium","High"))
```

## 11. First-Time Sales by Country, Month
```excel
=TEXT(MIN(IF($E$2:$E$633=E2, $B$2:$B$633)), "YYYY-MM")
```

**Pivot Table:**
- **Rows:** Country
- **Columns:** Month
- **Values:** GrossRevenue

<img width="652" height="300" alt="image" src="https://github.com/user-attachments/assets/2d3625e2-95d5-458f-970c-1538d2056770" />

This tracks revenue growth from the first appearance month onwards.

## 12. ABC Analysis (Revenue per SKU)

**Pivot Table:**
- **Rows:** ProductCategory, SKU
- **Values:** Sum of GrossRevenue
- Sort in descending order

**Running Revenue:**
```excel
=SUM($B$4:B4)
```

**Running %:**
```excel
=RunningRevenue/Total Sum of GrossRevenue
```

**Classification (A = top 80%, B = next 15%, C = last 5%):**
```excel
=IF(F4<=0.8,"A",IF(F4<=0.95,"B","C"))
```
<img width="700" height="202" alt="image" src="https://github.com/user-attachments/assets/fd55b5cd-612e-4a17-bb34-4e1fc04cf20a" />

## 13. Salesperson Productivity
- Created a pivot table with **Salesperson** as rows, and **Count of OrderID**, **Sum of GrossRevenue**, and **Sum of GrossProfit** as values.
- Added a second pivot table on the same worksheet showing the total OrderID count for each salesperson.
- Used conditional formatting to highlight the **top 3 in green** and **bottom 3 in red**.
  
<img width="1084" height="346" alt="image" src="https://github.com/user-attachments/assets/90d6ddb4-0d37-47c9-9716-c29274e71b7a" />

## 14. Channel Mix & Cannibalization
Created a pivot table showing **Region**, **Channel**, and **GrossRevenue**.

<img width="613" height="236" alt="image" src="https://github.com/user-attachments/assets/4387c192-530e-4011-9578-822c4177ab1c" />

**Observations:**
> Americas shows strong Online revenue at 32.36%, indicating potential online cannibalization of retail sales, which sits at 15.29%.

## 15. Service Level Proxy
```excel
=IF(S2<=7,1,0)
```
This tracks speed performance by checking every order against a 7-day delivery deadline, giving a final score.

**Pivot Table:**
- **Rows:** Country
- **Columns:** ProductCategory
- **Values:** Average of Order Target (7 days), formatted as %
  
<img width="783" height="304" alt="image" src="https://github.com/user-attachments/assets/2fb834d4-7f12-43f8-913f-6cf81f82cb5c" />

## 16. Price Compliance
*Share of orders with DiscountPct > 20% by Region and Salesperson; list outliers.*

This formula calculates price compliance by dividing the number of orders with discounts over 20% by total order volume, giving the percentage of transactions that violated pricing guidelines:

```excel
=COUNTIF([@[DiscountPct Correct]], ">0.2") / COUNTA(A3)
```

**Pivot Table:**
- **Rows:** Region, Salesperson
- **Values:** Average PriceCompliance, formatted as %
- Insert a scatter plot to highlight outliers

<img width="1108" height="377" alt="image" src="https://github.com/user-attachments/assets/953e8d9d-43ac-4223-89cc-7f8554d7a10a" />

**Regional Outliers (Salesperson — Region):**

| Salesperson | Region(s) |
|---|---|
| D. Smith | Americas, Africa |
| O. Wang | Asia |
| A. Patel | Americas |
| I. Johnson | Americas |
| M. Rossi | Africa |
| C. Otieno | Asia, Africa |
| N. Brown | Europe |
| F. Müller | Asia |
| J. Njeri | Africa |
| L. Okafor | Americas, Asia |

## 17. Scenario Modeling (What-If)

### Create the "What If" Worksheet
| Cell | Label | Value |
|---|---|---|
| A2 | Discount Cap | B2: 10% |
| A3 | Cost Inflation | B3: 12% |
| A4 | Quantity Uplift | B4: 20% |

### Set Up "Sliders" Using Data Validation Dropdowns
Lock cells B2, B3, and B4 so they only allow the specific percentage ranges below.

**1. Discount Cap (0%–25%) — Cell B2**
1. Click cell **B2** on the What If sheet.
2. Go to **Data → Data Validation**.
3. Under **Allow**, change to **List**.
4. In the **Source** box, paste:
   ```
   0%, 5%, 10%, 15%, 20%, 25%
   ```
5. Click **OK**.

**2. Cost Inflation (0%–15%) — Cell B3**
1. Click cell **B3**.
2. **Data Validation → Allow: List**.
3. Source:
   ```
   0%, 2%, 5%, 8%, 10%, 12%, 15%
   ```
4. Click **OK**.

**3. Quantity Uplift (0%–20%) — Cell B4**
1. Click cell **B4**.
2. **Data Validation → Allow: List**.
3. Source:
   ```
   0%, 5%, 10%, 15%, 20%
   ```
4. Click **OK**.

<img width="373" height="185" alt="image" src="https://github.com/user-attachments/assets/9f084e4e-f778-47be-9fca-c7f399b650a5" />

### Add the 5 Required Columns to the Main Data Sheet
Go back to the data cleaning worksheet and add:

**Adjusted Discount:**
```excel
=MIN([@[DiscountPct Correct]], 'What If'!$B$2)
```

**Adjusted Cost:**
```excel
=[@UnitCost] * (1 + 'What If'!$B$3)
```

**Adjusted Quantity:**
```excel
=[@Quantity] * (1 + 'What If'!$B$4)
```

**Scenario Revenue:**
```excel
=[@[UnitPrice Correct]] * [@[Adjusted Quantity]] * (1 - [@[Adjusted Discount]])
```

**Scenario Profit:**
```excel
=[@[Scenario Revenue]] - ([@[Adjusted Cost]] * [@[Adjusted Quantity]])
```

### Compare to Baseline in the Pivot Table
1. Right-click the main pivot table and refresh.
2. Drag the original **Gross Profit** field into the values.
3. Drag the new **Scenario Profit** field directly underneath it in the values.

### Key Findings
- Profitability is most sensitive to **discount levels** and **cost inflation**.
- Increasing sales volume through quantity uplift improves revenue, but excessive discounting quickly erodes margins and can offset the benefits of higher sales.
- Rising product costs reduce gross profit unless compensated by increased volume or tighter discount controls.
- The most balanced outcome is achieved by maintaining a **moderate discount cap (15–20%)**, limiting cost increases where possible, and driving volume growth through improved sales performance rather than aggressive price reductions.
- **Controlling discounts has a greater positive impact on gross profit than simply increasing sales volume**, making pricing discipline a key lever for improving financial performance.

# Dashboard
<img width="1087" height="477" alt="image" src="https://github.com/user-attachments/assets/5dd8e342-55cd-4b14-8f04-f00282ede41b" />
