PART 1: BASIC EXCEL FORMULAS

Introduction

Basic Excel formulas help us perform calculations, summarize data, and analyse information efficiently.

These formulas are essential for anyone learning Microsoft Excel and Data Analytics.

---

1. SUM()

Purpose: Adds numbers in selected cells.

Syntax:
"=SUM(number1,number2,...)"

Example:
"=SUM(B2:B6)"

Sample Data:

Cell| Sales
B2| 100
B3| 200
B4| 150
B5| 250
B6| 300

Output: 1000

Explanation: Adds all sales values from B2 to B6.

---

2. AVERAGE()

Purpose: Calculates the arithmetic average.

Syntax: "=AVERAGE(range)"

Example: "=AVERAGE(B2:B6)"

Output: 200

Explanation: Divides the sum of numeric values by the number of numeric values.

---

3. COUNT()

Purpose: Counts cells containing numbers.

Example: "=COUNT(B2:B6)"

Output: 5

---

4. COUNTA()

Purpose: Counts non-empty cells.

Example: "=COUNTA(A2:A6)"

Explanation: Counts cells containing numbers, text, or other values.

---

5. COUNTBLANK()

Purpose: Counts empty cells.

Example: "=COUNTBLANK(A2:A10)"

Explanation: Returns the number of blank cells in the selected range.

---

6. MAX()

Purpose: Finds the largest numeric value.

Example: "=MAX(B2:B6)"

Output: 300

---

7. MIN()

Purpose: Finds the smallest numeric value.

Example: "=MIN(B2:B6)"

Output: 100

---

8. PRODUCT()

Purpose: Multiplies numbers.

Example: "=PRODUCT(B2:B3)"

If B2 = 10 and B3 = 5

Output: 50

---

9. ABS()

Purpose: Returns the absolute value of a number.

Example: "=ABS(-250)"

Output: 250

---

10. ROUND()

Purpose: Rounds a number to a specified number of decimal places.

Example: "=ROUND(25.678,2)"

Output: 25.68

---

11. ROUNDUP()

Purpose: Rounds a number away from zero.

Example: "=ROUNDUP(25.231,2)"

Output: 25.24

---

12. ROUNDDOWN()

Purpose: Rounds a number towards zero.

Example: "=ROUNDDOWN(25.239,2)"

Output: 25.23

---

13. INT()

Purpose: Rounds a number down to the nearest integer.

Example: "=INT(15.9)"

Output: 15

---

14. TRUNC()

Purpose: Removes decimal digits without rounding.

Example: "=TRUNC(15.987,2)"

Output: 15.98

---

15. MOD()

Purpose: Returns the remainder after division.

Example: "=MOD(17,5)"

Output: 2

---

16. POWER()

Purpose: Raises a number to a specified power.

Example: "=POWER(5,2)"

Output: 25

---

17. SQRT()

Purpose: Calculates the square root.

Example: "=SQRT(64)"

Output: 8

---

18. LARGE()

Purpose: Returns the nth largest value in a dataset.

Example: "=LARGE(B2:B6,2)"

Output: 250

Explanation: Returns the second-largest sales value.

---

19. SMALL()

Purpose: Returns the nth smallest value.

Example: "=SMALL(B2:B6,2)"

Output: 150

---

20. MEDIAN()

Purpose: Returns the middle value in a dataset.

Example: "=MEDIAN(B2:B6)"

Output: 200

---

Practice Questions

1. Calculate total sales using SUM().
2. Find average sales using AVERAGE().
3. Find the highest sales using MAX().
4. Find the lowest sales using MIN().
5. Count numeric entries using COUNT().
6. Find the second-highest sales using LARGE().
7. Calculate the remainder using MOD().
8. Find the median sales using MEDIAN().

---

Learning Outcome

After completing this section, learners should understand basic Excel calculations, counting functions, rounding functions, and basic statistical calculations.

Next Part: Logical and Conditional Excel Formulas.
