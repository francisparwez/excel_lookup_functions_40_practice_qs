# Excel Lookup Functions -- 40 Practice Questions

A practical Excel portfolio project covering **XLOOKUP, VLOOKUP, INDEX, and MATCH** through 40 real-world business scenarios: **20 beginner** and **20 intermediate** exercises.

The project includes a synthetic CSV dataset collection and individual practice files. The first fourteen completed exercises demonstrate an exact-match employee department lookup using XLOOKUP, an employee salary lookup using VLOOKUP, a product price lookup using XLOOKUP, a customer city lookup using INDEX + MATCH, a product name lookup using VLOOKUP, a missing-value message using IFNA with VLOOKUP, a salesperson name lookup using XLOOKUP with structured table references, an order date lookup using INDEX + MATCH, a warehouse stock lookup using XLOOKUP with SUMIF to calculate total stock across warehouses, a product price lookup using VLOOKUP with an absolute table reference, a student grade lookup using XLOOKUP, a supplier phone lookup using INDEX + MATCH, an employee department lookup by name using XLOOKUP, and an invoice amount lookup using VLOOKUP with exact matching.

## Project Objectives

- Practise exact-match lookups across employee, product, customer, order, supplier, invoice, student, delivery, and branch records.
- Understand the difference between XLOOKUP, VLOOKUP, and INDEX + MATCH.
- Use MATCH to identify relative row or column positions and INDEX to return values.
- Perform two-way lookups using row and column headers.
- Retrieve records using multiple criteria.
- Apply approximate matching to commission, delivery-fee, and salary-grade bands.
- Handle missing values, duplicate keys, wildcard searches, reverse searches, and multi-column results.
- Build confidence with lookup formulas used in everyday data-analysis and reporting work.

## Repository Structure

```text
excel_lookup_functions_40_practice_qs/
│
├── 1_beginner/
│   ├── 01_finding_employees_department.csv
│   ├── 02_find_an_employees_salary.csv
│   ├── 03_retrieve_product_price.csv
│   ├── 04_find_a_customers_city.csv
│   ├── 05_look_up_a_product_name.csv
│   ├── 06_return_a_missing_value_message.csv
│   ├── 07_find_a_salesperson.csv
│   ├── 08_retrieve_an_order_date.csv
│   ├── 09_find_stock_quantity.csv
│   ├── 10_use_an_absolute_reference.csv
│   ├── 11_look_up_a_student-s_grade.csv
│   ├── 12_find_a_supplier_contact.csv
│   ├── 13_return_a_department_using_a_name.csv
│   └── 14_find_an_invoice_amount.csv
│
├── dataset/
│   ├── Branches.csv
│   ├── CommissionBands.csv
│   ├── CustomerContactHistory.csv
│   ├── Customers.csv
│   ├── Deliveries.csv
│   ├── DeliveryWeightBands.csv
│   ├── EmployeeMonthlySales.csv
│   ├── Employees.csv
│   ├── Exercise_Map.csv
│   ├── Instructions.csv
│   ├── Invoices.csv
│   ├── MonthlySalesMatrix.csv
│   ├── OrderLines.csv
│   ├── Orders.csv
│   ├── ProductDescriptions.csv
│   ├── ProductPriceHistory.csv
│   ├── Products.csv
│   ├── README.txt
│   ├── RegionalRevenue.csv
│   ├── SalaryBands.csv
│   ├── Sales.csv
│   ├── Salespeople.csv
│   ├── Students.csv
│   ├── Suppliers.csv
│   └── WarehouseStock.csv
│
└── README.md
```

## Dataset Overview

All records are **synthetic and fictional**, created for learning and formula testing. The dataset is supplied as separate CSV files rather than a single multi-sheet Excel workbook. Import each CSV into Excel as a separate worksheet when practising formulas. The data files contain column headers in the first row and records below them.

---

---

CSV file Contents Main lookup practice

---

`Employees.csv` Employee ID, name, Department, salary,
department, salary, city and dynamic field city lookups

`Products.csv` SKU, product name, Product price, name and
category, price, stock category

`WarehouseStock.csv` SKU, product, First matching stock quantity with XLOOKUP; total quantity across warehouses with SUMIF; duplicate keys

`Customers.csv` Customer ID, name, Customer city and email
email, city

`Orders.csv` Order ID, customer ID, Order date and order date
not-found handling

`Sales.csv` Sale ID, date, Sales transaction
salesperson ID, revenue reference data

`Salespeople.csv` Employee ID and name Salesperson name lookup

`Suppliers.csv` Supplier ID, company, Supplier contact contact
person, phone details

`Invoices.csv` Invoice number, client, Invoice amount lookup reference data

`Students.csv` Student ID, student Student grade name, final
grade

`Deliveries.csv` Tracking number, Delivery status courier,
status

`Branches.csv` Branch code, branch Branch manager name,
manager

`MonthlySalesMatrix.csv` Employee IDs and MATCH position and
Jul--Dec sales columns two-way lookup

`EmployeeMonthlySales.csv` Employee ID, month, Two-criteria lookup sales

`CommissionBands.csv` Minimum sales and Approximate match: next
commission rate smaller threshold

`DeliveryWeightBands.csv` Maximum weight and Exact or next larger
delivery fee breakpoint

`ProductPriceHistory.csv` Product ID, product Last matching price name,
updated using reverse search price/date

`OrderLines.csv` Order ID, product, Return all matching
quantity order lines with FILTER

`ProductDescriptions.csv` Description, SKU, Wildcard and left
product, category, lookup price

`SalaryBands.csv` Minimum salary and Approximate salary-band
grade lookup

`RegionalRevenue.csv` Region and category Two-way lookup revenue
matrix

`CustomerContactHistory.csv` Customer ID, contact Last matching contact
name, updated date record

`Exercise_Map.csv` Question number, lookup Navigation guide for
input, source sheet and all 40 questions return field

`Instructions.csv` Dataset usage notes and Getting started
assumptions

`1_beginner/01_finding_employees_department.csv` Employee ID, name, Source data for
department, salary and Beginner Question 1 city

`1_beginner/02_find_an_employees_salary.csv` Employee records Source data and VLOOKUP
plus salary lookup example implementation for Beginner Question 2

`1_beginner/03_retrieve_product_price.csv` Product SKU, name, Source data and XLOOKUP
category, price and stock implementation for Beginner Question 3

`1_beginner/04_find_a_customers_city.csv` Customer ID, name, Source data and INDEX + MATCH
email, city implementation for Beginner Question 4

`1_beginner/05_look_up_a_product_name.csv` Product SKU, product Source data and VLOOKUP
name, category, price and stock implementation for Beginner Question 5

`1_beginner/06_return_a_missing_value_message.csv` Product SKU and Source data and IFNA with
product details VLOOKUP implementation for Beginner Question 6

`1_beginner/07_find_a_salesperson.csv` Salesperson reference Source data and XLOOKUP
IDs, names and lookup examples implementation for Beginner Question 7

`1_beginner/08_retrieve_an_order_date.csv` Order ID, customer ID, Source data and INDEX + MATCH
order date and lookup example implementation for Beginner Question 8

`1_beginner/09_find_stock_quantity.csv` SKU, product, warehouse, Source data and XLOOKUP / SUMIF
quantity, lookup SKU, first matching quantity and total stock implementation for Beginner Question 9

`1_beginner/10_use_an_absolute_reference.csv` Product SKU, name, price, Source data and VLOOKUP
stock quantity and lookup input implementation with an absolute table reference for Beginner Question 10

`1_beginner/11_look_up_a_student-s_grade.csv` Student ID, student name,
final grade and lookup input Source data and XLOOKUP implementation for Beginner Question 11

`1_beginner/12_find_a_supplier_contact.csv` Supplier ID, company, contact
person, phone and lookup input Source data and INDEX + MATCH implementation for Beginner Question 12

`1_beginner/13_return_a_department_using_a_name.csv` Employee ID, name,
department, salary, city and lookup input Source data and XLOOKUP implementation for Beginner Question 13

`1_beginner/14_find_an_invoice_amount.csv` Invoice number, client, amount
and lookup input Source data and VLOOKUP implementation for Beginner Question 14

---

---

## How to Use the Dataset

1. Open the required CSV file in Excel, or import it into a worksheet in your practice workbook.
2. Start with `dataset/Exercise_Map.csv` to identify the source file and lookup input for each question.
3. Open the corresponding source CSV and inspect its column headers.
4. Attempt the formula yourself before checking the worked formula in the practice guide.
5. Test the formula with another lookup value to confirm that it works beyond the supplied example.
6. For questions involving multiple conditions, approximate matching, or duplicate keys, read the relevant notes below.
7. Save each completed exercise in the appropriate practice folder and record your formula and result.

### Completed Exercise --- Beginner Question 1

**Objective:** Find an employee's department using their Employee ID.

**Source file:** `1_beginner/01_finding_employees_department.csv`

**Dataset columns:** Employee ID, Name, Department, Salary (PKR), City.

**Implementation:** The employee ID is entered in cell `G2`. The formula searches the Employee ID range and returns the corresponding Department.

```excel
=XLOOKUP(G2,A2:A71,C2:C71,"Not Found")
```

**Test case:** When `G2` contains `STAFF105`, the formula returns `Technology`. In the employee data, STAFF105 belongs to Laiba Baig and their department is Technology.

The lookup range `A2:A71` and return range `C2:C71` both cover the 70 employee records, keeping the lookup and return positions aligned.

### Completed Exercise --- Beginner Question 2

**Objective:** Find an employee's salary using their Employee ID.

**Source file:** `1_beginner/02_find_an_employees_salary.csv`

**Dataset columns:** Employee ID, Name, Department, Salary (PKR), City. The practice file also contains a lookup input and result area in columns G and H.

**Implementation:** The employee ID is entered in cell `G2`. VLOOKUP searches the Employee ID in the first column of `A2:E71` and returns the value from the fourth column, Salary (PKR). `FALSE` specifies an exact match.

```excel
=VLOOKUP(G2,A2:E71,4,FALSE)
```

**Test case:** The attached CSV currently shows `STAFF108` in `G2`, returning `74309` PKR in `H2`. The screenshot test using `STAFF105` returns `64748` PKR. Both results match the employee records in the dataset.

The table array `A2:E71` includes all five employee columns and 70 employee records. Salary is the fourth column within this selected range, so the VLOOKUP column index is `4`.

### Completed Exercise --- Beginner Question 3

**Objective:** Retrieve a product's unit price using its SKU.

**Source file:** `1_beginner/03_retrieve_product_price.csv`

**Dataset columns:** SKU, Product Name, Category, Price (PKR), Stock Quantity. The practice file also contains a lookup input and result area in columns G and H.

**Implementation:** The product SKU is entered in cell `G2`. XLOOKUP searches the SKU range `A2:A121` and returns the corresponding unit price from `D2:D121`. The custom not-found message is `Code Not Found`.

```excel
=XLOOKUP(G2,A2:A121,D2:D121,"Code Not Found")
```

**Test case:** The attached CSV contains `ITM0318` in `G2`. The formula returns `4787` PKR in `H2`, matching the Products data for Wireless Charger 038.

The lookup and return ranges each cover the 120 product records, from row 2 through row 121. The SKU is in column A and Price (PKR) is in column D.

### Completed Exercise --- Beginner Question 4

**Objective:** Find a customer's city using their Customer ID.

**Source file:** `1_beginner/04_find_a_customers_city.csv`

**Dataset columns:** Customer ID, Customer Name, Email, City. The practice file also contains a lookup input and result area in columns F and G.

**Implementation:** The customer ID is entered in cell `F2`. `MATCH` searches the Customer ID range `A2:A141` using `0` for an exact match and returns the relative position. `INDEX` uses that position to return the corresponding city from `D2:D141`.

```excel
=INDEX(D2:D141,MATCH(F2,A2:A141,0))
```

**Test case:** The attached CSV contains `BUYER0501` in `F2`. The formula returns `Karachi` in `G2`, matching the customer record for Dua Farooq.

The lookup and return ranges each cover the 140 customer records, from row 2 through row 141. Customer IDs are in column A and City is in column D.

### Completed Exercise --- Beginner Question 5

**Objective:** Look up a product's name using its SKU.

**Source file:** `1_beginner/05_look_up_a_product_name.csv`

**Dataset columns:** SKU, Product Name, Category, Price (PKR), Stock Quantity. The practice file also contains a lookup input and result area in columns G and H.

**Implementation:** The product SKU is entered in cell `G2`. VLOOKUP searches for the SKU in the first column of `A2:E121` and returns the corresponding Product Name from the second column. `FALSE` specifies an exact match.

```excel
=VLOOKUP(G2,A2:E121,2,FALSE)
```

**Test case:** The attached CSV contains `ITM0305` in `G2`. The formula returns `Travel Mug 025` in `H2`, matching the product record for SKU ITM0305.

The table array `A2:E121` includes all five product columns and 120 product records. Product Name is the second column within this selected range, so the VLOOKUP column index is `2`.

### Completed Exercise --- Beginner Question 6

**Objective:** Return a clear message when a product SKU cannot be found.

**Source file:** `1_beginner/06_return_a_missing_value_message.csv`

**Dataset columns:** SKU, Product Name, Category, Price (PKR), Stock Quantity. The practice file also contains lookup inputs in column `G` and product-name results in column `H`.

**Implementation:** The lookup SKU is entered in cell `G2`. VLOOKUP searches for an exact SKU match in the first column of `A2:E121` and returns the Product Name from the second column. `IFNA` catches the `#N/A` result when the SKU is absent and displays `SKU Not Found` instead.

```excel
=IFNA(VLOOKUP(G2,A2:E121,2,FALSE),"SKU Not Found")
```

**Test case:** The supplied lookup examples include valid SKUs and return their matching product names. To verify the missing-value handling, enter a nonexistent SKU such as `ITM9999` in `G12` and copy the formula into `H12`. The expected result is `SKU Not Found`.

The table array `A2:E121` contains 120 product records. Product Name is the second column in the selected range, and `FALSE` ensures an exact match. `IFNA` changes only the `#N/A` lookup error into the specified message.

### Completed Exercise --- Beginner Question 7

**Objective:** Retrieve a salesperson's name using their salesperson ID, matching the ID against a separate salesperson reference table.

**Source file:** `1_beginner/07_find_a_salesperson.csv`

**Dataset columns:** The practice CSV contains a salesperson reference list with `ID` and `Name` in columns A:B, plus lookup examples with salesperson IDs in column D and returned names in column E. The workbook screenshot also shows a `Salespeople` Excel table with `ID` and `Name` columns. The separate `Sales` query is connection-only in the shown workbook and is not included as a loaded sales transaction table in this practice CSV.

**Implementation:** The lookup ID is entered in cell `D2`. XLOOKUP searches the `ID` column of the `Salespeople` table and returns the corresponding value from its `Name` column. If an ID is not found, the formula displays `Unknown salesperson`. Structured table references make the formula refer to the named table columns rather than fixed cell ranges.

```excel
=XLOOKUP(D2,Salespeople[ID],Salespeople[Name],"Unknown salesperson")
```

**Test case:** The supplied example contains `STAFF127` in `D2`. The formula returns `Eman Siddiqui` in `E2`, matching the salesperson reference data.

The lookup and return arrays are the `ID` and `Name` columns of the `Salespeople` table. They contain 35 salesperson records in the supplied practice file. The sales transaction query should be loaded separately if the exercise is also used to enrich the full sales dataset with salesperson names.

### Completed Exercise --- Beginner Question 8

**Objective:** Retrieve an order date using its Order ID.

**Source file:** `1_beginner/08_retrieve_an_order_date.csv`

**Dataset columns:** Order ID, Customer ID, and Order Date. The practice file also contains a lookup input in cell `E3` and the returned date in cell `F3`.

**Implementation:** The order ID is entered in cell `E3`. `MATCH` searches the Order ID range `A2:A321` using `0` for an exact match and returns the relative row position. `INDEX` uses that position to return the corresponding Order Date from `C2:C321`.

```excel
=INDEX(C2:C321,MATCH(E3,A2:A321,0))
```

**Test case:** The supplied example contains `PO-07010` in `E3`. The formula returns `2026-03-10T00:00:00` in `F3`, corresponding to 10 March 2026 in the Orders data.

The lookup and return ranges each cover the 320 order records, from row 2 through row 321. Order IDs are in column A and Order Dates are in column C. The returned value may display with a time component (`T00:00:00`) because the CSV stores the dates in ISO datetime format; apply an Excel date format if a date-only display is preferred.

### Completed Exercise --- Beginner Question 9

**Objective:** Find a product's stock quantity and calculate its total stock across all warehouses using its SKU.

**Source file:** `1_beginner/09_find_stock_quantity.csv`

**Dataset columns:** SKU, Product, Warehouse, and Quantity. The practice file also contains a lookup SKU in cell `F2`, the first matching quantity in `G2`, and the total quantity in `H2`.

**Implementation:** The SKU is entered in cell `F2`. XLOOKUP searches the SKU range `A2:A361` and returns the first matching quantity from `D2:D361`. Because each SKU appears once per warehouse, XLOOKUP returns only the first matching warehouse record. SUMIF adds the quantities for every row matching the SKU to calculate total stock across all warehouses.

```excel
=XLOOKUP(F2,A2:A361,D2:D361,"SKU not found")
=SUMIF(A2:A361,F2,D2:D361)
```

**Test case:** The supplied example contains `ITM0307` in `F2`. XLOOKUP returns `117`, the quantity at Karachi DC, while SUMIF returns `444`, the combined quantity across Karachi DC (117), Lahore DC (148), and Islamabad DC (179).

The source data contains 360 warehouse-stock records, from row 2 through row 361, covering 120 SKUs across three warehouses. The SKU is in column A and Quantity is in column D. Use XLOOKUP when the first matching warehouse quantity is required, and SUMIF when the total quantity across all warehouses is required.

### Completed Exercise --- Beginner Question 10

**Objective:** Retrieve a product's price using its SKU while keeping the lookup table fixed when the formula is copied to other rows.

**Source file:** `1_beginner/10_use_an_absolute_reference.csv`

**Dataset columns:** SKU, Product Name, Price (PKR), and Stock Quantity. The practice file also contains a lookup SKU in cell `F2` and the returned price in cell `G2`.

**Implementation:** The product SKU is entered in cell `F2`. VLOOKUP searches the SKU in the first column of the fixed table range `$A$2:$C$121` and returns the price from the third column. `FALSE` specifies an exact match. The dollar signs make the table range absolute, so it does not shift when the formula is copied down; the lookup cell `F2` remains relative.

```excel
=VLOOKUP(F2,$A$2:$C$121,3,FALSE)
```

**Test case:** The supplied example contains `ITM0311` in `F2`. The formula returns `3310` PKR in `G2`, matching the product record for Bluetooth Speaker 031.

The table array `$A$2:$C$121` covers all 120 product records and remains fixed when copied. Price (PKR) is the third column within the selected range, so the VLOOKUP column index is `3`.

### Completed Exercise --- Beginner Question 11

**Objective:** Find a student's final grade using their Student ID.

**Source file:** `1_beginner/11_look_up_a_student-s_grade.csv`

**Dataset columns:** Student ID, Student Name, and Final Grade. The practice file also contains a lookup Student ID in cell `E2` and the returned grade in cell `F2`.

**Implementation:** The Student ID is entered in cell `E2`. XLOOKUP searches the Student ID range `A2:A91` and returns the corresponding Final Grade from `C2:C91`. If the ID is not found, the formula displays `Student Not Found`.

```excel
=XLOOKUP(E2,A2:A91,C2:C91,"Student Not Found")
```

**Test case:** The supplied example contains `LEARN0313` in `E2`. The formula returns `A` in `F2`, matching Arham Hashmi's student record.

The lookup and return ranges each cover the 90 student records, from row 2 through row 91. Student IDs are in column A and Final Grades are in column C.

### Completed Exercise --- Beginner Question 12

**Objective:** Find a supplier's phone number using their Supplier ID.

**Source file:** `1_beginner/12_find_a_supplier_contact.csv`

**Dataset columns:** Supplier ID, Company, Contact Person, and Phone. The practice file also contains a lookup Supplier ID in cell `F2` and the returned phone value in cell `G2`.

**Implementation:** The Supplier ID is entered in cell `F2`. `MATCH` searches the Supplier ID range `A2:A76` using `0` for an exact match and returns its relative position. `INDEX` uses that position to return the corresponding Phone value from `D2:D76`.

```excel
=INDEX(D2:D76,MATCH(F2,A2:A76,0))
```

**Test case:** The supplied example contains `VEND210` in `F2`. The formula returns `-2000238` in `G2`, matching the value stored for VEND210 in the source CSV.

The lookup and return ranges each cover the 75 supplier records, from row 2 through row 76. Supplier IDs are in column A and Phone values are in column D. The phone values in the supplied CSV are inconsistent, but this exercise focuses on verifying the lookup formula.

### Completed Exercise --- Beginner Question 13

**Objective:** Find an employee's department using their name.

**Source file:** `1_beginner/13_return_a_department_using_a_name.csv`

**Dataset columns:** Employee ID, Name, Department, Salary (PKR), and City. The practice file also contains a lookup employee name in cell `G2` and the returned department in cell `H2`.

**Implementation:** The employee name is entered in cell `G2`. XLOOKUP searches the Name range `B2:B71` and returns the corresponding Department from `C2:C71`. If the name is not found, the formula displays `Name Not Found`.

```excel
=XLOOKUP(G2,B2:B71,C2:C71,"Name Not Found")
```

**Test case:** The supplied example contains `Sameer Baig` in `G2`. The formula returns `Business Development` in `H2`, matching the first occurrence of that name in the employee data.

The lookup and return ranges each cover the 70 employee records, from row 2 through row 71. Because employee names are not unique in the dataset, XLOOKUP returns the department associated with the first matching name.

### Completed Exercise --- Beginner Question 14

**Objective:** Find an invoice amount using its invoice number.

**Source file:** `1_beginner/14_find_an_invoice_amount.csv`

**Dataset columns:** Invoice Number, Client, and Amount (PKR). The practice file also contains a lookup invoice number in cell `E2` and the returned amount in cell `F2`.

**Implementation:** The invoice number is entered in cell `E2`. VLOOKUP searches for an exact invoice-number match in the first column of `A2:C351` and returns the invoice amount from the third column. `FALSE` specifies an exact match.

```excel
=VLOOKUP(E2,A2:C351,3,FALSE)
```

**Test case:** The supplied example contains `BILL-04023` in `E2`. The formula returns `PKR 78,482.00` in `F2`, matching the invoice record for Business Client 23.

The table array `A2:C351` covers the 350 invoice records. Invoice Number is the first column and Amount (PKR) is the third column in the selected range. Exact matching is appropriate because invoice numbers are identifiers.

## Exercise Coverage

### Beginner --- Questions 1--20

---

---

Questions Skills -----------------------------------
----------------------------------- 1--4 Employee department, salary,
product price, customer city

5--8 Product name, missing-value message, salesperson name, order date

9--12 Duplicate SKU stock lookup, absolute references, student grade,
supplier phone

13--16 Lookup by name, invoice amount, MATCH position, INDEX by
position

17--20 Delivery status, product category, branch manager, customer
email

---

---

### Intermediate --- Questions 21--40

---

---

Questions Skills -----------------------------------
----------------------------------- 21--22 Two-way employee/month
lookup with INDEX + MATCH and nested XLOOKUP

23--24 Two-condition lookup with XLOOKUP and INDEX + MATCH

25--27 Approximate commission and delivery-fee band lookups

28--29 Reverse search for latest price and return all matching order
lines

30--32 Wildcard search and left lookup with XLOOKUP / INDEX + MATCH

33--36 Dynamic return column, IFNA, structured references and
multi-column return

37--40 Last matching contact, salary band, two-way regional revenue and
INDEX/MATCH/MATCH

---

---

## Important Formula Notes

### Exact matching

Use exact matching for IDs, codes, invoice numbers, tracking numbers, and other unique keys.

```excel
=XLOOKUP(E2,A2:A100,C2:C100,"Not found")
=VLOOKUP(E2,A2:C100,3,FALSE)
=INDEX(C2:C100,MATCH(E2,A2:A100,0))
```

### Approximate matching

- `XLOOKUP` match mode `-1`: exact match or next smaller item.
- `XLOOKUP` match mode `1`: exact match or next larger item.
- `VLOOKUP` with `TRUE`: approximate match; the first column must be sorted ascending.
- `MATCH` with `1`: exact match or next smaller item; the lookup range must be sorted ascending.

The `CommissionBands.csv` and `SalaryBands.csv` files contain ascending minimum thresholds. The `DeliveryWeightBands.csv` file contains ascending upper breakpoints for practising next-larger matching. For the delivery-fee exercise, use the next larger breakpoint as specified in the practice guide.

### Duplicate keys

- `WarehouseStock.csv` contains the same SKU in more than one warehouse. A normal XLOOKUP returns the first matching row; use `SUMIF` to add all matching warehouse quantities.
- `ProductPriceHistory.csv` has multiple price records for each product, ordered so that the latest record is last for that product. Use XLOOKUP search mode `-1` to retrieve the latest price.
- `OrderLines.csv` contains multiple products per order. Use `FILTER` to return every matching line rather than expecting a single-result lookup.
- `CustomerContactHistory.csv` has multiple contacts per customer. Use a last-match pattern to retrieve the most recent row.

### Dynamic arrays

Some exercises return multiple cells or rows. Ensure the destination cells are empty so the result can spill. If Excel displays `#SPILL!`, check for occupied cells in the spill range.

### Excel compatibility

- **XLOOKUP, FILTER, and dynamic-array examples:** Microsoft Excel 365 or Excel 2021+.
- **VLOOKUP and INDEX + MATCH:** Supported in older Excel versions.
- Some older Excel versions may require Ctrl + Shift + Enter for array-based multi-condition formulas.

## Data Quality and Assumptions

- IDs are stored consistently as text, for example `STAFF101`, `ITM0301`, and `BUYER0501`.
- Lookup keys are intentionally repeated only in files where duplicate behaviour is part of the exercise.
- Approximate-match threshold tables are ordered as required by their formulas.
- Dates in the CSV files use ISO format (`YYYY-MM-DD`) and may be interpreted by Excel as dates when imported.
- Currency values are expressed in Pakistani Rupees (PKR).
- `Exercise_Map.csv` includes a sample lookup input for each question. Some inputs are deliberately missing to practise not-found handling.
- The employee department exercise uses 70 employee records, from row 2 through row 71 in Excel after importing the CSV with its header row.

---

## Learning Outcome

By completing all 40 exercises, you should be able to choose an appropriate lookup method, construct formulas confidently, troubleshoot common lookup errors, and apply lookup techniques to practical business datasets.

**Recommended order:** Complete Beginner Questions 1--14 first, then Questions 15--20, followed by Intermediate Questions 21--24 and finally Questions 25--40.
