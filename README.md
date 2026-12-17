# Excel Sales & Inventory Management System

An end-to-end Microsoft Excel project covering data import, cleansing, table formatting, calculated fields, conditional formatting, summary formulas, pivot tables/charts, lookup automation, sheet protection, dynamic filtering, and print report setup.

## Dataset Overview

-   **Source File:** `SalesData.txt` (loaded starting at cell `A1` on `Sales_Database` via **Import Data** / comma-delimited import).
-   **Scale:**65,000 rows of raw sales and inventory records.
-   **Key Columns:** `OrderID`, `SalesRep`,`Product`,`Category`, Region`, `UnitsSold`, `UnitPrice`, `OrderDate`, plus derived fields `Total Sales` and           `Quarter`).

## Project Workflow

### 1. Data Import & Cleaning

-   Configure **Import Data** in the ribbon via **Customize Ribbon** and import the comma-delimited text file into `Sales_Database` ).
-   Clean leading/trailing spaces with `TRIM` and standardize casing with `PROPER` and `UPPER`, pasting values back with `Ctrl + Alt + V`).
-   Replace missing `Category`, `Region`, and `SalesRep` entries with `Unknown` and missing `UnitsSold` / `UnitPrice` values with `0'.
-   Remove duplicate records (`Alt + A + M`), validate numeric `UnitsSold` using `ISNUMBER` (replacing `NA` with `0`), format prices as currency, and replace           errors with `0`.

### 2. Table Formatting & Calculated Columns

-   Format the dataset as a table named `Sales_Table`, disable banded rows, set the sheet tab color to Blue, Accent 1, Darker 25%, and add a merged title header.
-   Add **Total Sales** (`UnitsSold * UnitPrice`) formatted as currency with two decimal places.
-   Add **Quarter** using `MONTH` and `ROUNDUP` (`ROUNDUP(MONTH(date)/3, 0)`).

### 3. Conditional Formatting & Summary Formulas

-   Apply conditional formatting rules such as highlighting top sales, low units/sales, and date/value highlights.
-   Build summary counts and totals using `COUNTIF` and `SUMIFS` across regions and categories .
### 4. Pivot Tables, Charts, Slicers & Timeline

-   Create pivot charts and pivot tables on `Chart_Sheet` and `Report` for category performance, regional sales, monthly trends, sales rep totals, and category unit sales.
-   Add **Region** and **Category** slicers plus a date **Timeline** connected across pivot tables/charts via **Report Connections** .

### 5. Lookup Sheet, Data Validation & Protection

-   Create a `Lookup` sheet with an `OrderID` drop-down list (`Alt + D + L`) and use `XLOOKUP` to pull matching fields dynamically .
-   Unlock `A2` while locking formula cells, protect the sheet with a password (`123`), and add a comment instructing users to select an `OrderID`.

### 6. Filtering, Page Setup & Finalization

-   Use `FILTER` to extract `Electronics` and `Apparel` records, convert to values for sorting and top-5 pivot analysis, and insert a custom header logo via **Page Setup** .
-   Configure landscape orientation, print area (`A1:J105`), horizontal/vertical centering, header/footer page numbers, document title metadata (`Sales Management Report`), and save the workbook (45:59-49:06).
