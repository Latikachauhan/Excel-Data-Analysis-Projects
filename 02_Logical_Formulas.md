PART 2: LOGICAL EXCEL FORMULAS

Introduction

Logical formulas in Excel help us make decisions based on conditions. They are useful for data analysis, classification, reporting, and decision-making.

---

1. IF Function

Purpose: Checks a condition and returns one value if TRUE and another if FALSE.

Syntax:

=IF(logical_test, value_if_true, value_if_false)

Example:

=IF(B2>=40,"Pass","Fail")

If B2 is 65, the result is "Pass".

2. IFS Function

Purpose: Checks multiple conditions and returns the result for the first TRUE condition.

Syntax:

=IFS(condition1,result1,condition2,result2)

Example:

=IFS(B2>=90,"A",B2>=75,"B",B2>=40,"C",B2<40,"Fail")

3. AND Function

Purpose: Returns TRUE if all conditions are TRUE.

Syntax:

=AND(condition1,condition2)

Example:

=AND(B2>=40,C2>=40)

4. OR Function

Purpose: Returns TRUE if at least one condition is TRUE.

Syntax:

=OR(B2>=40,C2>=40)

5. NOT Function

Purpose: Reverses a logical value. TRUE becomes FALSE and FALSE becomes TRUE.

Example:

=NOT(B2>50)

6. IFERROR Function

Purpose: Returns a custom result if a formula produces an error.

Example:

=IFERROR(A2/B2,"Invalid Calculation")

7. IFNA Function

Purpose: Returns a custom value when a formula returns #N/A.

Example:

=IFNA(VLOOKUP(E2,A2:C10,2,FALSE),"Not Found")

8. SWITCH Function

Purpose: Compares an expression against multiple values and returns the matching result.

Example:

=SWITCH(A2,"A","Excellent","B","Good","C","Average","Other")

9. XOR Function

Purpose: Returns TRUE when an odd number of conditions are TRUE.

Example:

=XOR(A2>50,B2>50)

10. TRUE Function

Purpose: Returns the logical value TRUE.

Example:

=TRUE()

11. FALSE Function

Purpose: Returns the logical value FALSE.

Example:

=FALSE()

12. ISBLANK Function

Purpose: Checks whether a cell is empty.

Example:

=ISBLANK(A2)

13. ISNUMBER Function

Purpose: Checks whether a cell contains a number.

Example:

=ISNUMBER(A2)

14. ISTEXT Function

Purpose: Checks whether a cell contains text.

Example:

=ISTEXT(A2)

15. ISERROR Function

Purpose: Checks whether a formula or value contains any Excel error.

Example:

=ISERROR(A2/B2)

16. ISNA Function

Purpose: Checks whether a value is the #N/A error.

Example:

=ISNA(A2)

17. ISLOGICAL Function

Purpose: Checks whether a cell contains TRUE or FALSE.

Example:

=ISLOGICAL(A2)

18. ISFORMULA Function

Purpose: Checks whether a cell contains a formula.

Example:

=ISFORMULA(A2)

19. IF with AND

Purpose: Returns a result when all specified conditions are satisfied.

Example:

=IF(AND(B2>=40,C2>=40),"Pass","Fail")

20. IF with OR

Purpose: Returns a result when at least one specified condition is satisfied.

Example:

=IF(OR(B2>=40,C2>=40),"Qualified","Not Qualified")

---

Practical Dataset

Student| Marks| Attendance
Rahul| 85| 90
Priya| 35| 80
Aman| 65| 45
Neha| 92| 95
Rohit| 25| 30

Practice Questions

1. Use IF to identify students who passed or failed (passing marks: 40).
2. Use IFS to assign grades based on marks.
3. Use AND to check whether marks are at least 40 and attendance is at least 75.
4. Use OR to check whether marks are at least 90 or attendance is at least 90.
5. Use ISNUMBER to check whether the marks are numeric.
6. Use IFERROR to handle division errors.
7. Use IF with AND to identify students who meet both conditions.

---

Important Notes

- Logical formulas are useful for decision-making.
- IF, AND, and OR are commonly used together.
- IFERROR helps handle formula errors.
- IFS is useful when multiple conditions need to be checked.
- Always test formulas with different data values.

Tools: Microsoft Excel

Learning Area: Data Analytics
