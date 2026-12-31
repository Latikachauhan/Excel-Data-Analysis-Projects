PART 5: ADVANCED EXCEL FORMULAS

Introduction

Advanced Excel formulas help users perform complex calculations, analyse large datasets, automate tasks, and build dynamic reports.

These formulas are useful for Data Analysts, Business Analysts, Financial Analysts, and professionals working with Microsoft Excel.

---

SECTION A: CONDITIONAL AGGREGATION FUNCTIONS

1. SUMIFS Function

Purpose: Adds values that meet multiple specified conditions.

Syntax:

=SUMIFS(sum_range,criteria_range1,criteria1,[criteria_range2,criteria2],...)

Example:

=SUMIFS(C2:C10,A2:A10,"Laptop",B2:B10,"North")

Adds sales from column C where the product is Laptop and the region is North.

2. COUNTIFS Function

Purpose: Counts cells or records that meet multiple conditions.

Syntax:

=COUNTIFS(criteria_range1,criteria1,[criteria_range2,criteria2],...)

Example:

=COUNTIFS(A2:A10,"Laptop",B2:B10,"North")

Counts records where the product is Laptop and the region is North.

3. AVERAGEIFS Function

Purpose: Calculates the average of values that meet multiple conditions.

Syntax:

=AVERAGEIFS(average_range,criteria_range1,criteria1,...)

Example:

=AVERAGEIFS(C2:C10,A2:A10,"Laptop")

Calculates the average sales value for Laptop.

4. SUMPRODUCT Function

Purpose: Multiplies corresponding array values and adds the results. It can also perform conditional calculations.

Syntax:

=SUMPRODUCT(array1,[array2],...)

Example:

=SUMPRODUCT(B2:B5,C2:C5)

Calculates total revenue from quantity multiplied by price.

5. SUBTOTAL Function

Purpose: Calculates subtotals such as SUM, AVERAGE, COUNT, and MAX. It can ignore filtered-out rows.

Syntax:

=SUBTOTAL(function_num,ref1,[ref2],...)

Example:

=SUBTOTAL(9,C2:C10)

Calculates the sum of visible values when rows are filtered.

Important: Function number 9 represents SUM. Function number 109 represents SUM while also ignoring manually hidden rows.

6. AGGREGATE Function

Purpose: Performs calculations such as SUM, AVERAGE, COUNT, and LARGE with options to ignore errors or hidden rows.

Syntax:

=AGGREGATE(function_num,options,array,[k])

Example:

=AGGREGATE(9,6,C2:C10)

Calculates the sum while ignoring error values.

---

SECTION B: DYNAMIC ARRAY FUNCTIONS

7. UNIQUE Function

Purpose: Returns unique values from a range or array.

Syntax:

=UNIQUE(array,[by_col],[exactly_once])

Example:

=UNIQUE(A2:A20)

Returns distinct values from the selected range.

8. SORTBY Function

Purpose: Sorts an array based on the values in another range or array.

Syntax:

=SORTBY(array,by_array1,[sort_order1],...)

Example:

=SORTBY(A2:C10,C2:C10,-1)

Sorts the dataset by the third column in descending order.

9. SEQUENCE Function

Purpose: Generates a sequence of numbers in an array.

Syntax:

=SEQUENCE(rows,[columns],[start],[step])

Example:

=SEQUENCE(5,1,1,1)

Returns numbers from 1 to 5 vertically.

10. TAKE Function

Purpose: Returns a specified number of rows or columns from the beginning or end of an array.

Syntax:

=TAKE(array,rows,[columns])

Example:

=TAKE(A2:C20,5)

Returns the first five rows of the selected range.

11. DROP Function

Purpose: Removes a specified number of rows or columns from the beginning or end of an array.

Syntax:

=DROP(array,rows,[columns])

Example:

=DROP(A2:C20,2)

Removes the first two rows from the selected range.

12. VSTACK Function

Purpose: Combines arrays vertically, placing one below another.

Syntax:

=VSTACK(array1,[array2],...)

Example:

=VSTACK(A2:C5,A8:C11)

Combines two datasets vertically.

13. HSTACK Function

Purpose: Combines arrays horizontally, placing one beside another.

Syntax:

=HSTACK(array1,[array2],...)

Example:

=HSTACK(A2:A5,C2:C5)

Combines two columns horizontally.

14. CHOOSECOLS Function

Purpose: Returns selected columns from an array.

Example:

=CHOOSECOLS(A1:E10,1,3,5)

Returns columns 1, 3, and 5.

15. CHOOSEROWS Function

Purpose: Returns selected rows from an array.

Example:

=CHOOSEROWS(A1:E10,1,3,5)

Returns rows 1, 3, and 5.

---

SECTION C: ADVANCED FORMULA TECHNIQUES

16. LET Function

Purpose: Assigns names to calculation results or values inside a formula, making complex formulas easier to read and manage.

Syntax:

=LET(name1,name_value1,calculation)

Example:

=LET(total,SUM(B2:B10),total*10%)

Calculates 10% of the total.

17. LAMBDA Function

Purpose: Creates reusable custom functions using Excel formulas without VBA.

Syntax:

=LAMBDA(parameter,calculation)

Example:

=LAMBDA(x,x*2)(5)

Result: 10

Note: You can also save a LAMBDA formula in Name Manager to reuse it like a custom Excel function.

18. MAP Function

Purpose: Applies a LAMBDA calculation to each value in an array and returns an array of results.

Syntax:

=MAP(array1,LAMBDA(parameter,calculation))

Example:

=MAP(A2:A5,LAMBDA(x,x*2))

Doubles each value in the selected range.

19. BYROW Function

Purpose: Applies a LAMBDA calculation to each row of an array.

Syntax:

=BYROW(array,LAMBDA(row,calculation))

Example:

=BYROW(B2:D5,LAMBDA(row,SUM(row)))

Calculates the sum of each row.

20. BYCOL Function

Purpose: Applies a LAMBDA calculation to each column of an array.

Syntax:

=BYCOL(array,LAMBDA(column,calculation))

Example:

=BYCOL(B2:D5,LAMBDA(col,SUM(col)))

Calculates the sum of each column.

---

SECTION D: STATISTICAL & DATA ANALYSIS FUNCTIONS

21. PERCENTILE.INC Function

Purpose: Returns the k-th percentile of values in a dataset, including the endpoints.

Syntax:

=PERCENTILE.INC(array,k)

Example:

=PERCENTILE.INC(B2:B10,0.9)

Returns the 90th percentile.

22. QUARTILE.INC Function

Purpose: Returns a quartile of a dataset.

Syntax:

=QUARTILE.INC(array,quart)

Example:

=QUARTILE.INC(B2:B10,1)

Returns the first quartile (25th percentile).

23. RANK.EQ Function

Purpose: Returns the rank of a number in a list. Equal values receive the same rank.

Syntax:

=RANK.EQ(number,ref,[order])

Example:

=RANK.EQ(B2,$B$2:$B$10,0)

Ranks the value in B2 from highest to lowest.

24. CORREL Function

Purpose: Calculates the correlation coefficient between two datasets.

Syntax:

=CORREL(array1,array2)

Example:

=CORREL(B2:B10,C2:C10)

Returns a correlation coefficient between -1 and +1.

25. FORECAST.LINEAR Function

Purpose: Predicts a future value using linear regression based on existing data.

Syntax:

=FORECAST.LINEAR(x,known_y's,known_x's)

Example:

=FORECAST.LINEAR(11,B2:B10,A2:A10)

Predicts the y-value for x = 11 based on the known data.

26. STDEV.S Function

Purpose: Calculates the sample standard deviation of a dataset.

Example:

=STDEV.S(B2:B10)

Measures how spread out the sample values are.

27. VAR.S Function

Purpose: Calculates the sample variance of a dataset.

Example:

=VAR.S(B2:B10)

Calculates the variance of the sample values.

28. MEDIAN Function

Purpose: Returns the middle value of a dataset.

Example:

=MEDIAN(B2:B10)

Returns the median value.

29. MODE.SNGL Function

Purpose: Returns the most frequently occurring number in a dataset.

Example:

=MODE.SNGL(B2:B10)

Returns the mode of the dataset.

30. LARGE Function

Purpose: Returns the k-th largest value in a dataset.

Example:

=LARGE(B2:B10,2)

Returns the second-largest value.

31. SMALL Function

Purpose: Returns the k-th smallest value in a dataset.

Example:

=SMALL(B2:B10,2)

Returns the second-smallest value.

---

SECTION E: FINANCIAL FUNCTIONS

32. PMT Function

Purpose: Calculates the periodic payment for a loan based on a constant interest rate and payment schedule.

Syntax:

=PMT(rate,nper,pv,[fv],[type])

Example:

=PMT(10%/12,60,500000)

Calculates the monthly payment for a loan of 500,000 at an annual interest rate of 10% over 60 months.

Note: The result is generally negative because it represents an outgoing payment.

33. FV Function

Purpose: Calculates the future value of an investment based on a constant interest rate and periodic payments.

Syntax:

=FV(rate,nper,pmt,[pv],[type])

Example:

=FV(8%/12,60,-5000)

Calculates the future value of monthly payments of 5,000 over 60 months at an annual interest rate of 8%.

34. PV Function

Purpose: Calculates the present value of an investment or series of future payments.

Syntax:

=PV(rate,nper,pmt,[fv],[type])

Example:

=PV(8%/12,60,-5000)

Calculates the present value of monthly payments of 5,000 over 60 months at an annual interest rate of 8%.

35. NPV Function

Purpose: Calculates the net present value of an investment using a discount rate and future cash flows.

Syntax:

=NPV(rate,value1,[value2],...)

Example:

=NPV(10%,B2:B6)+B1

Calculates net present value by adding the initial cash flow in B1 separately.

---

SECTION F: ERROR CHECKING & VALIDATION

36. IFERROR Function

Purpose: Returns a custom value when a formula produces an error.

Example:

=IFERROR(A2/B2,"Check Data")

Displays Check Data if the calculation produces an error.

37. IFNA Function

Purpose: Returns a custom result when a formula returns the #N/A error.

Example:

=IFNA(XLOOKUP(E2,A2:A10,B2:B10),"Not Found")

Displays Not Found if the lookup returns #N/A.

38. ISERROR Function

Purpose: Checks whether a value or formula returns an error.

Example:

=ISERROR(A2/B2)

Returns TRUE if the calculation produces an error.

39. ISNUMBER Function

Purpose: Checks whether a value is numeric.

Example:

=ISNUMBER(A2)

Returns TRUE if A2 contains a number.

40. ISBLANK Function

Purpose: Checks whether a cell is empty.

Example:

=ISBLANK(A2)

Returns TRUE if A2 is blank.

---

PRACTICAL DATASET

Use the following sample sales dataset to practise advanced Excel formulas.

Order ID| Product| Region| Quantity| Unit Price
O101| Laptop| North| 2| 55000
O102| Mouse| South| 5| 500
O103| Keyboard| East| 3| 1200
O104| Laptop| South| 1| 55000
O105| Monitor| North| 2| 12000
O106| Mouse| East| 4| 500
O107| Keyboard| North| 2| 1200
O108| Monitor| South| 1| 12000
O109| Laptop| East| 2| 55000

Assume the dataset is stored in cells A2:E10.

Add a new column F named Total Sales.

In F2, enter:

=D2*E2

Copy the formula down to F10.

Practice Questions

1. Use SUMIFS to calculate total sales for Laptop.
2. Use COUNTIFS to count orders from the North region.
3. Use AVERAGEIFS to calculate average sales for Laptop.
4. Use SUMPRODUCT to calculate total sales using quantity and unit price.
5. Use SUBTOTAL to calculate visible sales after applying filters.
6. Use UNIQUE to display distinct product names.
7. Use SORTBY to sort products by total sales.
8. Use RANK.EQ to rank orders by total sales.
9. Use LARGE to find the highest order value.
10. Use SMALL to find the lowest order value.
11. Use MEDIAN to calculate the median order value.
12. Use CORREL to analyse the relationship between quantity and total sales.
13. Use FILTER to display only North region orders.
14. Use SEQUENCE to generate numbers from 1 to 10.
15. Use LET to calculate total sales and apply a percentage.
16. Use IFERROR to handle calculation errors.
17. Use AGGREGATE to calculate a total while ignoring errors.

---

IMPORTANT NOTES

- SUMIFS, COUNTIFS, and AVERAGEIFS support multiple conditions.
- SUMPRODUCT is useful for array-based calculations.
- SUBTOTAL is useful when working with filtered datasets.
- AGGREGATE can ignore errors and hidden rows depending on its options.
- Dynamic array formulas can return multiple results and spill into neighbouring cells.
- LET makes complex formulas easier to understand and maintain.
- LAMBDA allows users to create reusable custom functions.
- Statistical formulas help analyse patterns, variation, and relationships in data.
- Financial formulas are useful for loan and investment calculations.
- Always check data types, ranges, and formula results.

Compatibility Note: Some functions such as TAKE, DROP, VSTACK, HSTACK, MAP, BYROW, BYCOL, and newer dynamic array functions require supported Microsoft 365 or Excel versions.

---

LEARNING OUTCOMES

After practising these advanced formulas, you should be able to:

- Perform conditional calculations on large datasets.
- Analyse data using statistical functions.
- Build dynamic and automated reports.
- Create reusable and efficient formulas.
- Perform financial calculations.
- Handle errors and validate data.
- Prepare advanced Excel analysis for real-world projects.

---

EXCEL FORMULA HANDBOOK: COMPLETION

This is Part 5 of the Excel Formula Handbook.

The complete handbook contains:

1. Basic Excel Formulas
2. Logical Excel Formulas
3. Lookup & Reference Excel Formulas
4. Text & Date Excel Formulas
5. Advanced Excel Formulas

Tool: Microsoft Excel

Learning Area: Data Analytics

Repository: Excel-Data-Analysis-Project
