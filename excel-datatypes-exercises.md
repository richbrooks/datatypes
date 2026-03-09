# Excel Data Types: Learner Exercises (No Answers)

Use this worksheet with:

- `excel-datatypes.md` (workshop guide)
- `RawData.csv` (practice data)

Do not use the answer key until you complete all sections.

## Setup

1. Import `RawData.csv` into Excel.
2. Convert the imported range to a table named `RawData`.
3. Confirm the source columns are present:

- `SKUText`
- `AmountNum`
- `OrderDate`
- `ActiveFlag`
- `AmountText`
- `DateText`
- `BoolText`

## Section A: Text Data Type (60 min)

Create new columns and write formulas for each task.

1. Clean leading/trailing spaces from `SKUText`.
2. Convert `SKUText` to uppercase.
3. Extract text before `-` from `SKUText`.
4. Extract text after `-` from `SKUText`.
5. Return only numeric characters from `SKUText`.
6. Return `TRUE` if `SKUText` contains `AX` (case-insensitive).

Checks:

1. You can explain when to use `TRIM`, `TEXTBEFORE`, and `TEXTAFTER`.
2. Your formulas handle rows with no hyphen without errors.

## Section B: Number Data Type (60 min)

1. Round `AmountNum` to 2 decimals.
2. Create an absolute-value version of `AmountNum`.
3. Create a thousand-bucket column using `FLOOR`.
4. Calculate total `AmountNum` where `ActiveFlag=TRUE`.
5. Calculate average `AmountNum` where value is greater than zero.
6. Count rows where `ActiveFlag=TRUE` and `AmountNum>0`.

Checks:

1. You can explain the difference between `SUMIFS` and `COUNTIFS`.
2. Aggregations update correctly when filters are changed.

## Section C: Date Data Type (60 min)

1. Calculate days since `OrderDate`.
2. Calculate end-of-month for each `OrderDate`.
3. Return weekday name for each `OrderDate`.
4. Add 30 days to each `OrderDate`.
5. Calculate workdays between `OrderDate` and today.
6. Create an age bucket: `0-30`, `31-90`, `90+`.

Checks:

1. Results are true dates (not text labels).
2. You can explain when `NETWORKDAYS` is preferable to simple subtraction.

## Section D: Boolean Data Type (45 min)

1. Convert `ActiveFlag` into labels `Active` or `Inactive`.
2. Create a logical test for `ActiveFlag=TRUE` and `AmountNum>0`.
3. Create a logical test for inactive rows or negative amounts.
4. Convert boolean to numeric (`TRUE`=1, `FALSE`=0).
5. Use `FILTER` to return only active rows.

Checks:

1. You can explain how `AND`, `OR`, and `NOT` differ.
2. You can identify text booleans versus logical booleans.

## Section E: Cross-Type Conversions (45 min)

Build parsed columns from text sources.

1. Parse `AmountText` to number.
2. Parse `DateText` to date.
3. Parse `BoolText` to logical.
4. Convert `AmountNum` to currency-formatted text.
5. Convert `OrderDate` to ISO text (`yyyy-mm-dd`).
6. Convert `ActiveFlag` to text (`TRUE`/`FALSE`).
7. Convert `OrderDate` to date serial number.
8. Build a strict text-to-boolean parser that accepts only `TRUE` and `FALSE`.

Checks:

1. Conversion formulas use explicit error handling.
2. You can identify rows that fail parsing.

## Section F: Validation and QA (20 min)

Assume parsed columns are named `AmountParsed`, `DateParsed`, `BoolParsed`.

1. Count parse errors for amount.
2. Count parse errors for date.
3. Count parse errors for boolean.
4. Create a single `RowQuality` status:

- `OK` if all parsed columns are valid
- `CHECK` if any parsed column failed

Checks:

1. You can quickly isolate bad rows.
2. Error counts match visible bad values.

## Section G: Power Query Challenge (60 min)

Create a Power Query transformation that:

1. Imports `RawData`.
2. Sets base types intentionally.
3. Adds parsed columns for amount/date/boolean from text.
4. Uses safe parsing with `try ... otherwise`.
5. Preserves original raw text columns.
6. Loads results back to a worksheet table.

Deliverables:

1. Final query with readable step names.
2. One screenshot or note showing rows where parsing failed.
3. A brief explanation of how locale impacts amount/date parsing.

## Final Reflection (10 min)

Answer in 1-2 sentences each:

1. Which data type mismatch caused the most issues?
2. Which formula pattern solved the most issues?
3. Where should conversion happen in production: source, Power Query, or worksheet formulas?
4. What quality checks would you keep in every workbook?
