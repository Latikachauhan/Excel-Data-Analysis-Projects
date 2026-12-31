PART 3: LOOKUP & REFERENCE EXCEL FORMULAS

Introduction

Lookup and Reference formulas in Microsoft Excel help us find, retrieve, and reference specific information from large datasets.

These formulas are widely used in Data Analytics, reporting, data management, and business analysis.

---

1. VLOOKUP Function

Purpose: Searches for a value in the first column of a table and returns a value from another column in the same row.

Syntax:

=VLOOKUP(lookup_value,table_array,col_index_num,[range_lookup])

Example:

=VLOOKUP(E2,A2:C6,2,FALSE)

This searches for the value in E2 in the first column of A2:C6 and returns the matching value from the second column.

Important: Use FALSE for an exact match.

---

2. HLOOKUP Function

Purpose: Searches for a value in the first row of a table and returns a value from a specified row.

Syntax:

=HLOOKUP(lookup_value,table_array,row_index_num,[range_lookup])

Example:

=HLOOKUP(B1,A1:E3,2,FALSE)

This searches in the first row and returns the matching value from the second row.

---

3. XLOOKUP Function

Purpose: Searches for a value in a range and returns a corresponding value from another range.

Syntax:

=XLOOKUP(lookup_value,lookup_array,return_array,[if_not_found])

Example:

=XLOOKUP(E2,A2:A6,B2:B6,"Not Found")

This searches for E2 in A2:A6 and returns the matching value from B2:B6.

Important: XLOOKUP supports exact matching by default and can search in different directions.

---

4. INDEX Function

Purpose: Returns a value from a specified position in a range or array.

Syntax:

=INDEX(array,row_num,[column_num])

Example:

=INDEX(B2:B6,3)

This returns the third value from the range B2:B6.

---

5. MATCH Function

Purpose: Finds the relative position of a value in a range.

Syntax:

=MATCH(lookup_value,lookup_array,[match_type])

Example:

=MATCH("Laptop",A2:A6,0)

This returns the position of Laptop in A2:A6.

Important: Use 0 for an exact match.

---

6. INDEX + MATCH

Purpose: Combines INDEX and MATCH to find and retrieve data from a table.

Example:

=INDEX(B2:B6,MATCH(E2,A2:A6,0))

MATCH finds the position of E2, and INDEX returns the corresponding value from B2:B6.

---

7. XMATCH Function

Purpose: Finds the relative position of an item in a range or array.

Syntax:

=XMATCH(lookup_value,lookup_array,[match_mode],[search_mode])

Example:

=XMATCH("Laptop",A2:A6,0)

This returns the position of Laptop using an exact match.

---

8. CHOOSE Function

Purpose: Selects a value from a list based on its position number.

Syntax:

=CHOOSE(index_num,value1,value2,...)

Example:

=CHOOSE(2,"Excel","SQL","Power BI")

Result: SQL

---

9. OFFSET Function

Purpose: Returns a reference to a range that is a specified number of rows and columns away from a starting reference.

Syntax:

=OFFSET(reference,rows,cols,[height],[width])

Example:

=OFFSET(A1,2,1)

This refers to the cell two rows down and one column to the right of A1.

---

10. INDIRECT Function

Purpose: Returns a reference specified by a text string.

Syntax:

=INDIRECT(ref_text,[a1])

Example:

=INDIRECT("B2")

This returns the value from cell B2.

---

11. ROW Function

Purpose: Returns the row number of a reference.

Example:

=ROW(B5)

Result: 5

---

12. COLUMN Function

Purpose: Returns the column number of a reference.

Example:

=COLUMN(C5)

Result: 3

---

13. ROWS Function

Purpose: Counts the number of rows in a reference or array.

Example:

=ROWS(A2:A10)

Result: 9

---

14. COLUMNS Function

Purpose: Counts the number of columns in a reference or array.

Example:

=COLUMNS(A1:D1)

Result: 4

---

15. ADDRESS Function

Purpose: Creates a cell reference as text using a row number and column number.

Syntax:

=ADDRESS(row_num,column_num)

Example:

=ADDRESS(3,2)

Result: $B$3

---

16. FORMULATEXT Function

Purpose: Displays the formula used in a referenced cell as text.

Example:

=FORMULATEXT(C2)

This displays the formula written in cell C2.

---

17. CHOOSECOLS Function

Purpose: Returns selected columns from an array or range.

Syntax:

=CHOOSECOLS(array,col_num1,[col_num2],...)

Example:

=CHOOSECOLS(A1:D10,1,3)

This returns the first and third columns from the selected range.

---

18. CHOOSEROWS Function

Purpose: Returns selected rows from an array or range.

Syntax:

=CHOOSEROWS(array,row_num1,[row_num2],...)

Example:

=CHOOSEROWS(A1:D10,1,3,5)

This returns rows 1, 3, and 5 from the selected range.

---

19. FILTER Function

Purpose: Filters a range or array based on specified conditions.

Syntax:

=FILTER(array,include,[if_empty])

Example:

=FILTER(A2:C10,B2:B10="Laptop","No Data Found")

This returns rows where the product category in column B is Laptop.

---

20. SORT Function

Purpose: Sorts the contents of a range or array.

Syntax:

=SORT(array,[sort_index],[sort_order],[by_col])

Example:

=SORT(A2:C10,2,-1)

This sorts the selected data by its second column in descending order.

---

Practical Dataset

Use the following sample dataset to practise lookup and reference formulas.

Product ID| Product| Price| Category
P101| Laptop| 55000| Electronics
P102| Mouse| 500| Accessories
P103| Keyboard| 1200| Accessories
P104| Monitor| 12000| Electronics
P105| Printer| 8500| Electronics

Assume the dataset is stored in cells A2:D6.

Practice Questions

1. Use VLOOKUP to find the price of Laptop.
2. Use XLOOKUP to find the category of Monitor.
3. Use INDEX and MATCH together to find the price of Keyboard.
4. Use MATCH to find the position of Printer.
5. Use XMATCH to find the position of Mouse.
6. Use ROW to find the row number of cell C5.
7. Use COLUMN to find the column number of D2.
8. Use ROWS to count the rows in A2:A6.
9. Use COLUMNS to count the columns in A2:D6.
10. Use FILTER to display only Electronics products.
11. Use SORT to arrange products by price in descending order.
12. Use CHOOSE to select one value from a list.

---

Important Notes

- VLOOKUP searches vertically, while HLOOKUP searches horizontally.
- XLOOKUP is a modern and flexible alternative to VLOOKUP and HLOOKUP.
- INDEX and MATCH can work together for flexible lookups.
- MATCH and XMATCH return positions, not the actual matching values.
- OFFSET and INDIRECT can create dynamic references, but excessive use may make workbooks harder to maintain.
- FILTER, SORT, CHOOSECOLS, and CHOOSEROWS are available in supported modern Excel versions.
- Always check the lookup range and exact-match settings to avoid incorrect results.

---

Learning Outcomes

After practising these formulas, you should be able to:

- Find information in large datasets.
- Retrieve matching values from tables.
- Work with cell and range references.
- Filter and sort data dynamically.
- Perform flexible lookups for data analysis.

Tool: Microsoft Excel

Learning Area: Data Analytics

Repository: Excel-Data-Analysis-Projects
