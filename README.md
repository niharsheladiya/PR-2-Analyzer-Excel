<!-- Animated Header for Project Name -->
<p align="center">
  <img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=700&size=42&duration=3000&pause=1000&color=2E86C1&center=true&vCenter=true&width=700&lines=Welcome+to+Analyser+%F0%9F%93%8A;Beginner-Friendly+Excel+Analytics;Turn+Raw+Data+Into+Smart+Insights+%E2%9C%A8" alt="Analyser Typing Animation" />
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white" alt="Excel Badge" />
  <img src="https://img.shields.io/badge/Level-Beginner%20Friendly-brightgreen?style=for-the-badge" alt="Beginner Friendly Badge" />
  <img src="https://img.shields.io/badge/Dataset-200%20Sales%20Records-orange?style=for-the-badge" alt="Dataset Badge" />
  <img src="https://img.shields.io/badge/Worksheets-8%20Organized%20Tabs-blue?style=for-the-badge" alt="Sheets Badge" />
  <img src="https://img.shields.io/badge/Compatibility-Universal%20Formulas-purple?style=for-the-badge" alt="Compatibility Badge" />
  <img src="https://img.shields.io/badge/Status-Completed-success?style=for-the-badge" alt="Status Badge" />
</p>

---

## 📑 Table of Contents

1. [About the Project](#-about-the-project)
2. [Video Demo](#-video-demo)
3. [Project Objectives](#-project-objectives)
4. [Complete Workbook Architecture (8 Sheets)](#-complete-workbook-architecture-8-sheets)
5. [Deep Dive: Every Excel Function Used & Why](#-deep-dive-every-excel-function-used--why)
6. [Key Data Insights & Storytelling](#-key-data-insights--storytelling)
7. [Design & Error-Prevention Fixes](#-design--error-prevention-fixes)
8. [How to Open, Explore & Use This Project](#-how-to-open-explore--use-this-project)
9. [Folder & File Information](#-folder--file-information)
10. [Who This Project Is For](#-who-this-project-is-for)
11. [Author & Credits](#-author--credits)

---

## 📖 About the Project

**Analyser** is a complete, clean, and beginner-friendly **Microsoft Excel Data Analysis** project created to transform raw sales transactions (**200 records**) into clear, visual, and actionable business insights.

Instead of using complicated VBA macros, Power Query scripts, or newer Excel-only formulas that often break on older versions of Excel, **Analyser** is built 100% with **classic, universal Excel formulas**. That means anyone—from a student learning Excel for the first time to a manager reviewing a monthly report—can open this workbook, click on any cell, and immediately understand how the numbers work!

---

## 🎥 Video Demo

> **Want to see Analyser in action?** Watch the complete walkthrough video below:
>
> 🔗 **Video Demo Link:** [Insert Your Video Demo Link Here](https://your-video-link-here.com)
>
> *(Tip: Upload your screen recording to YouTube, Google Drive, or Loom, then replace the placeholder URL above with your real link!)*

---

## 🎯 Project Objectives

Every tab in **Analyser** was carefully built to fulfill all 10 core project requirements:

- ✅ **Task 1:** Identify and visually highlight the **Top 10 Customers** using Conditional Formatting.
- ✅ **Task 2:** Build an interactive **What-If Analysis** model to test how discount changes affect total profit.
- ✅ **Task 3:** Perform **Linear Regression Analysis** to measure the relationship between Sales and Profit.
- ✅ **Task 4:** Calculate full **Descriptive Statistics** (`Mean`, `Median`, `Mode`, `StDev`, `Variance`, `Min`, `Max`, `Sum`, `Count`).
- ✅ **Task 5:** Track **Month-over-Month (MoM) Growth** with clear green **▲** and red **▼** trend arrows.
- ✅ **Task 6:** Enhance the raw dataset with dynamic date/time helper columns (`Timestamp` & `Order_Month`).
- ✅ **Task 7:** Create a **High-Value Customer Lookup Table** using `INDEX` + `MATCH`.
- ✅ **Task 8:** Build a dynamic **Sales by Region & Product Category** matrix (Pivot-style summary).
- ✅ **Task 9:** Design a clean, non-overlapping **Visual Dashboard** with KPI cards and charts.
- ✅ **Task 10:** Include clear **Key Insights & Data Storytelling** in plain English.

---

## 🗂️ Complete Workbook Architecture (8 Sheets)

Here is a detailed breakdown of every single worksheet inside **`PR2_Analyzer_Completed_Fixed.xlsx`**:

| # | Sheet Name | Purpose | Key Elements Included |
|---|---|---|---|
| **1** | **`Dashboard`** 📊 | Executive overview of the entire dataset | **5 KPI Cards** (Total Sales, Total Profit, Total Orders, Avg Discount, Profit Margin), **3 Charts** (Region Bar Chart, Category Pie Chart, Monthly Trend Line Chart), and a **Key Insights & Data Storytelling** panel arranged in a clean 2-column grid with zero overlap. |
| **2** | **`Project Instructions`** 📝 | Documentation & checklist | Preserves the original project instructions alongside a **Completion Checklist** mapping Tasks 1–10 to their exact worksheet. |
| **3** | **`Dataset`** 🗃️ | Single source of truth | Contains all **200 original sales records** untouched, plus two added helper columns: **`Timestamp (NOW)`** in Column J and **`Order_Month`** in Column K. |
| **4** | **`Top Customers`** 🏆 | Customer performance & ranking | Aggregates all **30 unique `Customer_ID`s** using `SUMIF`, `COUNTIF`, and `RANK`. Automatically highlights the **Top 10 customers** in soft green and includes a side **High-Value Lookup Table** powered by `INDEX` + `MATCH`. |
| **5** | **`Monthly Growth`** 📈 | Time-series trend tracking | Tracks monthly Sales, Profit, Orders, and MoM Growth % from `2024-04` to `2025-04`. Features **Conditional Formatting**, custom number formatting, a dedicated **`Trend Arrow` column** (`▲ Up` / `▼ Down`), and a Monthly Sales Line Chart. |
| **6** | **`Sales by Region & Product`** 🌍 | Multi-dimensional breakdown | Dynamic cross-tab matrix (**Region × Product Category**) built with `SUMIFS`, including Row Totals, Column Totals, Grand Total, and summary tables that directly feed the Dashboard charts. |
| **7** | **`What-If Analysis`** 💡 | Interactive discount simulator | Features a **yellow interactive input cell** where you can enter any discount percentage to immediately see Projected Profit. Also includes a **0%–30% Discount Scenario Table** and a comparison Bar Chart. |
| **8** | **`Stats & Regression`** 📉 | Statistical analysis & modeling | Full **Descriptive Statistics** table for `Sales`, `Quantity`, `Discount`, and `Profit` plus a **Linear Regression** section (`Profit vs Sales`) with plain-English explanations of every metric. |

---

## 🛠️ Deep Dive: Every Excel Function Used & Why

This section explains **every single formula** used in **Analyser**, what it does, and *why* it was chosen for this project.

### 1. Aggregation & Conditional Math
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `SUMIF()` | `Top Customers`, `Monthly Growth`, `Sales by Region & Product` | Adds up Sales or Profit only when a single condition matches (e.g., for one specific Customer ID or one specific Month). Much faster and less error-prone than manual filtering! |
| `SUMIFS()` | `Sales by Region & Product` | Adds up Sales based on **two conditions at the same time** (matching both a specific `Region` AND a specific `Product_Category`). Creates a live, auto-updating Pivot-style matrix without needing to manually refresh a PivotTable. |
| `COUNTIF()` | `Top Customers`, `Monthly Growth` | Counts how many orders belong to each customer or month, making it easy to measure purchase frequency. |
| `AVERAGE()` | `Dashboard`, `Stats & Regression` | Calculates the arithmetic mean (average) for KPI cards like Average Discount and descriptive stats. |
| `MIN()` & `MAX()` | `Stats & Regression` | Finds the lowest and highest values in `Sales`, `Quantity`, `Discount`, and `Profit` so you immediately know the data range. |
| `SUM()` & `COUNT()` | `Dashboard`, `Stats & Regression`, Totals | Computes grand totals and verifies that all 200 rows are counted accurately. |

### 2. Lookup & Ranking Functions
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `RANK()` | `Top Customers` | Automatically assigns a rank (1 to 30) to every customer based on their total sales—making it effortless to spot Top 10 customers. |
| `INDEX()` + `MATCH()` | `Top Customers` (High-Value Lookup Table) | Works together like a supercharged `VLOOKUP` that can look left or right without breaking if columns move. Used to pull the exact Customer IDs, Sales, and Orders for Ranks 1–10 cleanly. |

### 3. Date, Time & Text Functions
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `NOW()` | `Dataset` (Column J) | Automatically inserts the current date and time stamp whenever the workbook is opened or recalculated (Task 6). |
| `TEXT()` | `Dataset` (Column K: `=TEXT(H2,"yyyy-mm")`) | Converts full dates (e.g., `2024-04-15`) into a clean sortable month format (`2024-04`) so `SUMIF` can group monthly sales cleanly without complex date ranges. |

### 4. Logic & Error-Handling Functions
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `IF()` | `Monthly Growth` (`Trend Arrow` column) | Checks whether Month-over-Month growth is positive (`>0`), negative (`<0`), or zero, and displays `▲ Up`, `▼ Down`, or `— Flat` so trends are instantly readable. |
| `IFERROR()` | `Stats & Regression` | Prevents ugly `#N/A` or `#DIV/0!` errors from ruining the look of the sheet, displaying a clean, friendly message instead. |

### 5. Statistics & Linear Regression Functions
| Function | Where It's Used | Why It Was Used |
|---|---|---|
| `MEDIAN()` | `Stats & Regression` | Finds the exact middle value of the dataset. Unlike the Mean, Median is not skewed by unusually high or low outliers. |
| `STDEV()` | `Stats & Regression` | Measures **Standard Deviation** (how spread out the numbers are from the average). Used the classic `STDEV()` instead of `STDEV.S()` for 100% compatibility with all Excel versions. |
| `VAR()` | `Stats & Regression` | Calculates **Sample Variance** (the squared spread of the data). Used classic `VAR()` instead of `VAR.S()` to avoid `#NAME?` errors. |
| `SLOPE()` | `Stats & Regression` | Finds the steepness of the regression line—telling you how much **Profit** increases for every **$1 increase in Sales** (`$0.3509`). |
| `INTERCEPT()` | `Stats & Regression` | Finds where the regression line crosses the vertical axis (`-$1.03`), completing the prediction formula: `Profit = 0.3509 × Sales - $1.03`. |
| `RSQ()` | `Stats & Regression` | Calculates **$R^2$ (R-Squared)** = **`59.8%`**, showing how strongly Sales explain changes in Profit. |
| `CORREL()` | `Stats & Regression` | Measures the **Correlation Coefficient** between Sales and Profit to confirm a strong positive relationship. |
| `STEYX()` | `Stats & Regression` | Computes the **Standard Error of Estimate**, showing the average distance between actual profit values and predicted values. |

> **📝 Quick Note on Mode Values:**  
> Because all 200 decimal values in the **Sales** and **Profit** columns are unique (no exact duplicates repeat), Excel's standard `MODE()` returns `#N/A`. Using the classic statistical **Empirical Mode Formula**:
> $$\text{Mode} = (3 \times \text{Median}) - (2 \times \text{Mean})$$
> - **Sales Mode:** `$977.98`
> - **Profit Mode:** `$313.89`

---

## 💡 Key Data Insights & Storytelling

- **📈 Sales Strongly Drive Profit:** With an **$R^2$ of 59.8%**, the linear regression equation is **`Profit = 0.3509 × Sales - $1.03`**. That means roughly **$0.35 of every extra sales dollar** turns into profit on average.
- **💸 Discount Sensitivity:** The **What-If Analysis** tab proves that aggressive discounting rapidly cuts into profit margins. Keeping discounts controlled protects bottom-line earnings.
- **🏆 Top Customer Concentration:** Highlighting the **Top 10 out of 30 customers** makes it easy to identify high-value buyers who deserve loyalty rewards or priority support.
- **📅 Clear Monthly Momentum:** The **Monthly Growth** sheet uses green **▲** and red **▼** indicators so anyone can spot strong months and slowdowns in under two seconds.

---

## 🔧 Design & Error-Prevention Fixes

To make sure this workbook looks polished and works everywhere:
1. **Replaced Newer Dot-Functions:** Converted `STDEV.S`, `VAR.S`, and `MODE.SNGL` to classic `STDEV`, `VAR`, and `IFERROR(MODE(...))` to completely eliminate `#NAME?` errors.
2. **Visible Trend Arrows on Every Device:** Added both custom number formatting (`[Green]"▲ "+0.0%;[Red]"▼ "-0.0%;0.0%`), Conditional Formatting, AND a dedicated `Trend Arrow` text column (`▲ Up` / `▼ Down`).
3. **Clean Dashboard Grid:** Used a dedicated spacer column (`Column H`) to separate the left and right halves so the **Key Insights & Data Storytelling** box sits neatly next to the line chart with zero overlap.

---

## 🚀 How to Open, Explore & Use This Project

1. **Download** the completed Excel file: `PR2_Analyzer_Completed_Fixed.xlsx`.
2. **Open** it using **Microsoft Excel** (recommended), **LibreOffice Calc**, or **Google Sheets**.
3. Start on the **`Dashboard`** tab for the big-picture visual overview.
4. Click into the **`What-If Analysis`** tab and type any percentage (like `12%` or `20%`) into the **yellow input cell** to watch Projected Profit update live!
5. Explore **`Top Customers`**, **`Monthly Growth`**, and **`Sales by Region & Product`** to see how formulas connect directly back to the **`Dataset`** tab.
6. Review **`Stats & Regression`** for descriptive statistics and the linear regression equation.

---

## 📁 Folder & File Information

```text
Analyser/
├── PR2_Analyzer_Completed_Fixed.xlsx   # Final polished Excel workbook (8 tabs)
└── README.md                           # Complete project documentation (this file)
```

---

## 👥 Who This Project Is For

- 🎓 **Students & Beginners** learning how real-world Excel analytics dashboards are built without intimidating macros.
- 💼 **Business Owners & Analysts** looking for a clean template to track sales, discounts, customer rankings, and monthly growth.
- 🧑‍🏫 **Instructors & Reviewers** evaluating Excel formula accuracy, chart clarity, and data storytelling.

---

## 👨‍💻 Author & Credits

<p align="center">
  Made with ❤️, ☕, and Microsoft Excel
</p>

<!-- Animated Footer for Author Name -->
<p align="center">
  <img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=700&size=30&duration=3000&pause=1000&color=27AE60&center=true&vCenter=true&width=600&lines=Created+by+Nihar+Sheladiya+%F0%9F%91%A8%E2%80%8D%F0%9F%92%BB;Project%3A+Analyser+%F0%9F%93%8A;Thank+You+for+Visiting!+%F0%9F%8C%9F" alt="Nihar Sheladiya Typing Animation" />
</p>
