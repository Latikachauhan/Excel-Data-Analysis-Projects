PART 4: TEXT & DATE EXCEL FORMULAS

Introduction

Text and Date formulas in Microsoft Excel help us clean, manipulate, format, and analyse text and date values.

These formulas are useful in data cleaning, reporting, business analysis, and Data Analytics projects.

---

SECTION A: TEXT FUNCTIONS

1. LEFT Function

Purpose: Extracts a specified number of characters from the beginning of a text string.

Syntax:

=LEFT(text,[num_chars])

Example:

=LEFT("Data Analyst",4)

Result: Data

---

2. RIGHT Function

Purpose: Extracts characters from the right side of a text string.

Syntax:

=RIGHT(text,[num_chars])

Example:

=RIGHT("Data Analyst",7)

Result: Analyst

---

3. MID Function

Purpose: Extracts characters from the middle of a text string.

Syntax:

=MID(text,start_num,num_chars)

Example:

=MID("Data Analytics",6,9)

Result: Analytics

---

4. LEN Function

Purpose: Counts the total number of characters in a text string, including spaces.

Example:

=LEN("Excel Formula")

Result: 13

---

5. TRIM Function

Purpose: Removes extra spaces from text, leaving single spaces between words.

Example:

=TRIM("  Data   Analyst  ")

Result: Data Analyst

---

6. CLEAN Function

Purpose: Removes many non-printable characters from text.

Example:

=CLEAN(A2)

Useful for cleaning imported text data.

---

7. UPPER Function

Purpose: Converts text into uppercase letters.

Example:

=UPPER("data analyst")

Result: DATA ANALYST

---

8. LOWER Function

Purpose: Converts text into lowercase letters.

Example:

=LOWER("DATA ANALYST")

Result: data analyst

---

9. PROPER Function

Purpose: Capitalizes the first letter of each word.

Example:

=PROPER("data analyst")

Result: Data Analyst

---

10. CONCAT Function

Purpose: Combines text from multiple cells or strings.

Syntax:

=CONCAT(text1,[text2],...)

Example:

=CONCAT(A2," ",B2)

Combines the values of A2 and B2 with a space between them.

---

11. TEXTJOIN Function

Purpose: Combines text from multiple cells using a specified delimiter.

Syntax:

=TEXTJOIN(delimiter,ignore_empty,text1,...)

Example:

=TEXTJOIN(", ",TRUE,A2:A5)

Combines values from A2:A5 separated by commas and ignores empty cells.

---

12. FIND Function

Purpose: Finds the position of one text string inside another. It is case-sensitive.

Syntax:

=FIND(find_text,within_text,[start_num])

Example:

=FIND("A","Data Analytics")

Result: 2

---

13. SEARCH Function

Purpose: Finds the position of text inside another string. It is not case-sensitive.

Syntax:

=SEARCH(find_text,within_text,[start_num])

Example:

=SEARCH("analytics","Data Analytics")

Result: 6

---

14. SUBSTITUTE Function

Purpose: Replaces existing text with new text.

Syntax:

=SUBSTITUTE(text,old_text,new_text,[instance_num])

Example:

=SUBSTITUTE("Data Analyst","Analyst","Scientist")

Result: Data Scientist

---

15. REPLACE Function

Purpose: Replaces characters in a text string based on their position.

Syntax:

=REPLACE(old_text,start_num,num_chars,new_text)

Example:

=REPLACE("Data Analyst",6,7,"Scientist")

Result: Data Scientist

---

16. TEXT Function

Purpose: Converts a number into text using a specified number format.

Syntax:

=TEXT(value,format_text)

Example:

=TEXT(12500,"₹#,##0")

Result: ₹12,500

---

17. VALUE Function

Purpose: Converts a number stored as text into a numeric value.

Example:

=VALUE("1250")

Result: 1250

---

18. EXACT Function

Purpose: Checks whether two text strings are exactly the same, including letter case.

Example:

=EXACT("Excel","excel")

Result: FALSE

---

19. REPT Function

Purpose: Repeats text a specified number of times.

Example:

=REPT("*",5)

Result: ***

---

20. TEXTBEFORE Function

Purpose: Extracts text before a specified delimiter.

Example:

=TEXTBEFORE("Latika@gmail.com","@")

Result: Latika

---

21. TEXTAFTER Function

Purpose: Extracts text after a specified delimiter.

Example:

=TEXTAFTER("Latika@gmail.com","@")

Result: gmail.com

---

22. TEXTSPLIT Function

Purpose: Splits text into separate columns or rows using a delimiter.

Example:

=TEXTSPLIT("Excel,SQL,Power BI",",")

Result: Excel | SQL | Power BI

---

SECTION B: DATE & TIME FUNCTIONS

23. TODAY Function

Purpose: Returns the current date.

Example:

=TODAY()

Result: Current system date.

---

24. NOW Function

Purpose: Returns the current date and time.

Example:

=NOW()

Result: Current system date and time.

---

25. DATE Function

Purpose: Creates a date from year, month, and day values.

Syntax:

=DATE(year,month,day)

Example:

=DATE(2026,12,31)

Result: 31-Dec-2026 (depending on cell formatting).

---

26. DAY Function

Purpose: Extracts the day number from a date.

Example:

=DAY(DATE(2026,12,31))

Result: 31

---

27. MONTH Function

Purpose: Extracts the month number from a date.

Example:

=MONTH(DATE(2026,12,31))

Result: 12

---

28. YEAR Function

Purpose: Extracts the year from a date.

Example:

=YEAR(DATE(2026,12,31))

Result: 2026

---

29. DATEDIF Function

Purpose: Calculates the difference between two dates in years, months, or days.

Syntax:

=DATEDIF(start_date,end_date,unit)

Example:

=DATEDIF(DATE(2020,1,1),DATE(2026,1,1),"Y")

Result: 6

---

30. EOMONTH Function

Purpose: Returns the last day of a month a specified number of months before or after a starting date.

Syntax:

=EOMONTH(start_date,months)

Example:

=EOMONTH(DATE(2026,12,15),0)

Result: 31-Dec-2026

---

31. EDATE Function

Purpose: Returns a date a specified number of months before or after a starting date.

Example:

=EDATE(DATE(2026,1,15),3)

Result: 15-Apr-2026

---

32. WEEKDAY Function

Purpose: Returns the day of the week as a number.

Syntax:

=WEEKDAY(serial_number,[return_type])

Example:

=WEEKDAY(DATE(2026,12,31),2)

Result: 4

Monday = 1 and Sunday = 7 when return_type is 2.

---

33. WEEKNUM Function

Purpose: Returns the week number of a year for a given date.

Example:

=WEEKNUM(DATE(2026,12,31),2)

Result: 53

---

34. NETWORKDAYS Function

Purpose: Counts working days between two dates, excluding weekends and optional holidays.

Syntax:

=NETWORKDAYS(start_date,end_date,[holidays])

Example:

=NETWORKDAYS(DATE(2026,1,1),DATE(2026,1,10))

Result: 7

---

35. WORKDAY Function

Purpose: Returns a date after a specified number of working days, excluding weekends and optional holidays.

Syntax:

=WORKDAY(start_date,days,[holidays])

Example:

=WORKDAY(DATE(2026,1,1),5)

Result: 08-Jan-2026

---

36. DAYS Function

Purpose: Returns the number of days between two dates.

Example:

=DAYS(DATE(2026,1,10),DATE(2026,1,1))

Result: 9

---

37. DAYS360 Function

Purpose: Calculates the number of days between two dates using a 360-day year.

Example:

=DAYS360(DATE(2026,1,1),DATE(2026,2,1))

Result: 30

---

38. TIME Function

Purpose: Creates a time value from hour, minute, and second values.

Example:

=TIME(14,30,0)

Result: 2:30 PM

---

39. HOUR Function

Purpose: Extracts the hour from a time value.

Example:

=HOUR(TIME(14,30,0))

Result: 14

---

40. MINUTE Function

Purpose: Extracts the minute from a time value.

Example:

=MINUTE(TIME(14,30,0))

Result: 30

---

41. SECOND Function

Purpose: Extracts the second from a time value.

Example:

=SECOND(TIME(14,30,45))

Result: 45

---

PRACTICAL DATASET

Use this sample employee dataset to practise Text and Date formulas.

Employee ID| Full Name| Email| Joining Date
E101| Rahul Sharma| rahul@gmail.com| 01-Jan-2022
E102| Priya Verma| priya@gmail.com| 15-Mar-2023
E103| Aman Singh| aman@gmail.com| 10-Jun-2021
E104| Neha Gupta| neha@gmail.com| 20-Aug-2024
E105| Rohit Kumar| rohit@gmail.com| 05-Dec-2020

Assume the dataset is stored in cells A2:D6.

Practice Questions

1. Use LEFT to extract the first two characters from Employee ID.
2. Use RIGHT to extract the last three characters from Employee ID.
3. Use LEN to count the characters in Full Name.
4. Use PROPER to format employee names correctly.
5. Use UPPER to convert names into uppercase.
6. Use LOWER to convert email addresses into lowercase.
7. Use TEXTBEFORE to extract the username from an email address.
8. Use TEXTAFTER to extract the email domain.
9. Use YEAR to extract the joining year.
10. Use MONTH to extract the joining month.
11. Use DAY to extract the joining day.
12. Use TODAY to calculate the current date.
13. Use DATEDIF to calculate employee experience in years.
14. Use EOMONTH to find the last day of the joining month.
15. Use NETWORKDAYS to calculate working days between two dates.

---

IMPORTANT NOTES

- TRIM removes extra ordinary spaces, while CLEAN removes many non-printable characters.
- FIND is case-sensitive, while SEARCH is not case-sensitive.
- SUBSTITUTE replaces matching text, while REPLACE replaces text based on character position.
- TEXT converts a value into formatted text.
- TODAY and NOW update when Excel recalculates the worksheet.
- Date calculations depend on valid Excel date values.
- DATEDIF is supported in Excel but may not appear in the formula autocomplete list.
- TEXTBEFORE, TEXTAFTER, and TEXTSPLIT require a supported modern Excel version.
- NETWORKDAYS and WORKDAY exclude Saturday and Sunday by default.

---

LEARNING OUTCOMES

After practising these formulas, you should be able to:

- Clean and standardize text data.
- Extract useful information from text strings.
- Combine and format text values.
- Work with dates and time values.
- Calculate working days and date differences.
- Prepare datasets for Data Analytics projects.

Tool: Microsoft Excel

Learning Area: Data Analytics

Repository: Excel-Data-Analysis-Projects
