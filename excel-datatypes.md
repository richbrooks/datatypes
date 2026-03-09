# Excel Data Types: 6-Hour Workshop Guide

## Purpose

This guide is a complete 6-hour training plan and reference for Excel data types.
It covers text, numbers, dates, and booleans, including:

- Functions that work best with each data type
- Real examples of where each type struggles with other data types
- Conversion functions between all four types
- A dedicated Power Query typing and conversion section

## Companion Files

- `RawData.csv`: Hands-on practice data with clean and intentionally messy values.
- `excel-datatypes-student-guide.md`: Visual student reference with Mermaid diagrams and Markmap mind map.
- `excel-datatypes-exercises.md`: Learner worksheet with prompts only (no answers).
- `excel-datatypes-exercise-answer-key.md`: Formula and Power Query answer key.

## Learning Outcomes

By the end of this workshop, learners should be able to:

1. Identify whether a value is text, number, date, or boolean.
2. Choose functions that match the actual data type.
3. Diagnose type mismatch problems quickly.
4. Convert data safely between all core types.
5. Use Power Query to enforce and repair column data types.

## Agenda (360 Minutes / 6 Hours)

| Block | Minutes | Topic                      | Main Outcome                                    |
| ----- | ------: | -------------------------- | ----------------------------------------------- |
| 0     |      15 | Kickoff and workbook setup | Shared context and sample data loaded           |
| 1     |      60 | Text data type             | Clean, split, search, and standardize text      |
| 2     |      60 | Number data type           | Aggregate, round, and analyze numeric fields    |
| 3     |      60 | Date data type             | Perform calendar math and date intelligence     |
| 4     |      45 | Boolean data type          | Build reliable logical tests and filters        |
| 5     |      45 | Cross-type conversions     | Convert safely between text/number/date/boolean |
| 6     |      60 | Power Query data types     | Apply robust type management in ETL             |
| 7     |      15 | Recap and assessment       | Confirm mastery and common troubleshooting      |

## Setup: Practice Table (Use for All Examples)

Create an Excel table named `RawData` with these columns:

- `SKUText`
- `AmountNum`
- `OrderDate`
- `ActiveFlag`
- `AmountText`
- `DateText`
- `BoolText`

Sample rows:

| SKUText     | AmountNum | OrderDate  | ActiveFlag | AmountText | DateText      | BoolText |
| ----------- | --------: | ---------- | ---------- | ---------- | ------------- | -------- |
| INV-0001    |    1200.5 | 3/1/2026   | TRUE       | 1200.50    | 2026-03-01    | TRUE     |
| INV-0002    |     -45.7 | 3/15/2026  | FALSE      | -45.70     | 15/03/2026    | FALSE    |
| SKU-AX9     |         0 | 2/28/2026  | TRUE       | 0          | March 8, 2026 | Yes      |
| padded text |   1000000 | 12/31/2025 | FALSE      | 1,000,000  | 31-12-2025    | No       |

---

## Block 1 (60 min): Text Data Type

### What Text Is in Excel

Text is any value Excel treats as a string, including letters, symbols, IDs, and numbers stored as characters.

### Functions That Work Best with Text

| Function     | Use Case                        | Example                         |
| ------------ | ------------------------------- | ------------------------------- |
| `LEN`        | Count characters                | `=LEN(A2)`                      |
| `LEFT`       | Get leftmost characters         | `=LEFT(A2,3)`                   |
| `RIGHT`      | Get rightmost characters        | `=RIGHT(A2,4)`                  |
| `MID`        | Extract middle characters       | `=MID(A2,5,4)`                  |
| `TEXTBEFORE` | Get text before delimiter       | `=TEXTBEFORE(A2,"-")`           |
| `TEXTAFTER`  | Get text after delimiter        | `=TEXTAFTER(A2,"-")`            |
| `TEXTSPLIT`  | Split text into columns         | `=TEXTSPLIT(A2,"-")`            |
| `TRIM`       | Remove extra spaces             | `=TRIM(A5)`                     |
| `SUBSTITUTE` | Replace matching text           | `=SUBSTITUTE(A2,"INV","ORDER")` |
| `SEARCH`     | Find position, case-insensitive | `=SEARCH("AX",A4)`              |
| `EXACT`      | Case-sensitive match            | `=EXACT("abc","ABC")`           |
| `TEXTJOIN`   | Join values with delimiter      | `=TEXTJOIN("-",TRUE,A2,C2)`     |

### What Text Cannot Do Easily for Other Data Types

1. Text numbers do not aggregate reliably.

```excel
=SUM(E2:E5)
```

If `E2:E5` are text values, results are often wrong or zero.

2. Text dates cannot be used for date math without conversion.

```excel
=F2+7
```

Often returns `#VALUE!` because `F2` is text.

3. Text booleans (`"TRUE"`, `"FALSE"`) are not true logical values.

```excel
=COUNTIF(G2:G5,TRUE)
```

Usually returns `0` when cells contain text booleans.

### Practice Tasks

1. Extract only the numeric part from `SKUText`.
2. Standardize IDs to uppercase.
3. Remove extra spaces from dirty text.

---

## Block 2 (60 min): Number Data Type

### What Numbers Are in Excel

Numbers are values that support arithmetic directly: integer, decimal, currency, percentage.

### Functions That Work Best with Numbers

| Function                | Use Case           | Example                         |
| ----------------------- | ------------------ | ------------------------------- |
| `SUM`                   | Total values       | `=SUM(B2:B5)`                   |
| `SUMIFS`                | Conditional sum    | `=SUMIFS(B2:B5,D2:D5,TRUE)`     |
| `AVERAGE`               | Mean value         | `=AVERAGE(B2:B5)`               |
| `AVERAGEIFS`            | Conditional mean   | `=AVERAGEIFS(B2:B5,D2:D5,TRUE)` |
| `MIN` / `MAX`           | Find bounds        | `=MAX(B2:B5)`                   |
| `ROUND`                 | Round to precision | `=ROUND(B2,2)`                  |
| `ROUNDUP` / `ROUNDDOWN` | Force direction    | `=ROUNDUP(B2,0)`                |
| `INT`                   | Whole number floor | `=INT(B2)`                      |
| `MOD`                   | Remainder math     | `=MOD(B2,10)`                   |
| `ABS`                   | Absolute value     | `=ABS(B3)`                      |
| `CEILING` / `FLOOR`     | Bucket values      | `=CEILING(B2,5)`                |

### What Numbers Cannot Do Easily for Other Data Types

1. Numbers cannot preserve leading zeros for IDs.

If you type `00123` as number, it becomes `123`.

2. Numbers are poor label fields for joins and display.

`1000000` as raw number is harder to read without formatting.

3. Number values interpreted as dates can produce misleading outputs.

```excel
=EOMONTH(B2,1)
```

Works syntactically, but if `B2` is not a real date serial by design, output is meaningless.

### Practice Tasks

1. Create a conditional sum of `AmountNum` for active records.
2. Round all amounts to 2 decimals.
3. Create thousand-bucket bins using `FLOOR`.

---

## Block 3 (60 min): Date Data Type

### What Dates Are in Excel

Excel stores dates as serial numbers (days since system start date).
Time is the fractional part of that number.

### Functions That Work Best with Dates

| Function      | Use Case              | Example                    |
| ------------- | --------------------- | -------------------------- |
| `TODAY`       | Current date          | `=TODAY()`                 |
| `NOW`         | Current date + time   | `=NOW()`                   |
| `DATE`        | Build date from parts | `=DATE(2026,3,8)`          |
| `YEAR`        | Year component        | `=YEAR(C2)`                |
| `MONTH`       | Month component       | `=MONTH(C2)`               |
| `DAY`         | Day component         | `=DAY(C2)`                 |
| `WEEKDAY`     | Day of week index     | `=WEEKDAY(C2,2)`           |
| `EDATE`       | Add months            | `=EDATE(C2,1)`             |
| `EOMONTH`     | End of month          | `=EOMONTH(C2,0)`           |
| `WORKDAY`     | Business-day offsets  | `=WORKDAY(C2,10)`          |
| `NETWORKDAYS` | Workday count         | `=NETWORKDAYS(C2,TODAY())` |
| `DATEDIF`     | Difference in units   | `=DATEDIF(C2,TODAY(),"m")` |

### What Dates Cannot Do Easily for Other Data Types

1. Dates are bad free-form text labels unless formatted.

Changing a date cell to `General` shows serial numbers, not readable labels.

2. Text analysis functions can mislead on date values.

```excel
=LEFT(C2,4)
```

Returns part of the serial-text representation, not the year.

3. Date logic fails if source is text date in mixed formats.

```excel
=NETWORKDAYS(F2,TODAY())
```

Can fail or misread because `F2` is text.

### Practice Tasks

1. Compute days since order date.
2. Compute month-end date for each row.
3. Flag records older than 30 days.

---

## Block 4 (45 min): Boolean Data Type

### What Booleans Are in Excel

Boolean values are `TRUE` and `FALSE` logical states.

### Functions That Work Best with Booleans and Logic

| Function  | Use Case                   | Example                                       |
| --------- | -------------------------- | --------------------------------------------- |
| `IF`      | Binary branch              | `=IF(D2,"Active","Inactive")`                 |
| `IFS`     | Multi-branch logic         | `=IFS(B2<0,"Refund",B2=0,"Zero",B2>0,"Sale")` |
| `AND`     | All conditions must pass   | `=AND(D2,B2>0)`                               |
| `OR`      | Any condition may pass     | `=OR(B2<0,C2<TODAY())`                        |
| `NOT`     | Reverse boolean            | `=NOT(D2)`                                    |
| `XOR`     | Exactly one condition true | `=XOR(B2>0,D2)`                               |
| `IFERROR` | Fallback on errors         | `=IFERROR(VALUE(E2),0)`                       |
| `FILTER`  | Keep rows by boolean array | `=FILTER(A2:D5,D2:D5=TRUE)`                   |

### What Booleans Cannot Do Easily for Other Data Types

1. Booleans only represent two states; they do not capture "unknown" unless you use blanks/errors.

2. Booleans are not descriptive labels by themselves.

`TRUE` / `FALSE` is less useful for reporting than `"Active"` / `"Inactive"`.

3. Booleans are not calendar or numeric metrics unless mapped.

```excel
=D2+7
```

Coerces to number behavior (`TRUE` as `1`, `FALSE` as `0`) and is usually not meaningful business logic.

### Practice Tasks

1. Build a boolean expression for "active and positive amount".
2. Convert boolean results into readable labels.
3. Create a filtered view of only active orders.

---

## Block 5 (45 min): Conversion Functions Between All Core Types

### Conversion Principles

1. Convert early in your pipeline, not right before reporting.
2. Validate source text before conversion.
3. Be explicit with locale when decimals/dates vary by region.
4. Use error handling (`IFERROR`, `IFNA`, conditional checks).

### Conversion Matrix (Excel)

| From    | To      | Primary Function(s)        | Example                                                       |
| ------- | ------- | -------------------------- | ------------------------------------------------------------- |
| Text    | Number  | `VALUE`, `NUMBERVALUE`     | `=NUMBERVALUE(E2,".",",")`                                    |
| Text    | Date    | `DATEVALUE`                | `=DATEVALUE(F2)`                                              |
| Text    | Boolean | `IF` + text test           | `=IF(UPPER(G2)="TRUE",TRUE,IF(UPPER(G2)="FALSE",FALSE,NA()))` |
| Number  | Text    | `TEXT`                     | `=TEXT(B2,"#,##0.00")`                                        |
| Number  | Date    | Date serial mapping        | `=DATE(1900,1,1)+B2-1`                                        |
| Number  | Boolean | Logical comparison         | `=B2<>0`                                                      |
| Date    | Text    | `TEXT`                     | `=TEXT(C2,"yyyy-mm-dd")`                                      |
| Date    | Number  | `N` or `--`                | `=N(C2)`                                                      |
| Date    | Boolean | Date comparison            | `=C2>=TODAY()`                                                |
| Boolean | Text    | `IF`                       | `=IF(D2,"TRUE","FALSE")`                                      |
| Boolean | Number  | `--`, `N`                  | `=--D2`                                                       |
| Boolean | Date    | Explicit mapping with `IF` | `=IF(D2,TODAY(),"")`                                          |

### Examples of Conversion Pain Points

1. `DATEVALUE` can fail for ambiguous text dates (`03/04/2026` means different things by locale).
2. `VALUE` fails on non-numeric text (`"N/A"`, `"$1,200"` without cleaning).
3. Boolean text like `"Yes"` and `"No"` requires mapping before logical use.

### Recommended Defensive Patterns

```excel
=IFERROR(VALUE(E2),0)
```

```excel
=IFERROR(DATEVALUE(F2),"")
```

```excel
=LET(x,UPPER(TRIM(G2)),IF(x="TRUE",TRUE,IF(x="FALSE",FALSE,NA())))
```

---

## Block 6 (60 min): Power Query Data Type Coverage

### Why Power Query for Data Types

Power Query allows centralized, repeatable type handling before data reaches formulas, pivots, or dashboards.

### Core Data Types in Power Query

| UI Label             | M Type              | Notes                          |
| -------------------- | ------------------- | ------------------------------ |
| Text                 | `type text`         | Strings and IDs                |
| Whole Number         | `Int64.Type`        | Integer values                 |
| Decimal Number       | `type number`       | Floating-point numeric         |
| Fixed Decimal Number | `Currency.Type`     | Currency-safe decimal behavior |
| Date                 | `type date`         | Date only                      |
| Time                 | `type time`         | Time only                      |
| Date/Time            | `type datetime`     | Date and time                  |
| Date/Time/Timezone   | `type datetimezone` | Includes timezone offset       |
| Duration             | `type duration`     | Time intervals                 |
| True/False           | `type logical`      | Boolean values                 |
| Binary               | `type binary`       | Raw binary content             |
| Any                  | `type any`          | Unconstrained type             |

### Power Query Functions for Type Conversion

| Function                     | Typical Conversion             |
| ---------------------------- | ------------------------------ |
| `Table.TransformColumnTypes` | Set multiple column data types |
| `Number.FromText`            | Text to number                 |
| `Number.From`                | Generic to number              |
| `Text.From`                  | Any value to text              |
| `Date.FromText`              | Text to date                   |
| `Date.From`                  | Generic to date                |
| `DateTime.From`              | Generic to datetime            |
| `Date.ToText`                | Date to formatted text         |
| `Logical.From`               | Generic to logical             |
| `Value.Is`                   | Check if value matches a type  |
| `try ... otherwise`          | Safe conversion with fallback  |

### Example 1: Enforce Base Types

```powerquery
let
	Source = Excel.CurrentWorkbook(){[Name="RawData"]}[Content],
	#"Changed Type" = Table.TransformColumnTypes(
		Source,
		{
			{"SKUText", type text},
			{"AmountNum", type number},
			{"OrderDate", type date},
			{"ActiveFlag", type logical},
			{"AmountText", type text},
			{"DateText", type text},
			{"BoolText", type text}
		}
	)
in
	#"Changed Type"
```

### Example 2: Convert Dirty Text into Typed Columns Safely

```powerquery
let
	Source = Excel.CurrentWorkbook(){[Name="RawData"]}[Content],
	#"Typed Raw" = Table.TransformColumnTypes(
		Source,
		{{"AmountText", type text}, {"DateText", type text}, {"BoolText", type text}}
	),
	#"Amount From Text" = Table.AddColumn(
		#"Typed Raw",
		"Amount",
		each try Number.FromText([AmountText]) otherwise null,
		type number
	),
	#"Date From Text" = Table.AddColumn(
		#"Amount From Text",
		"OrderDateParsed",
		each try Date.FromText([DateText]) otherwise null,
		type date
	),
	#"Boolean From Text" = Table.AddColumn(
		#"Date From Text",
		"IsActiveParsed",
		each
			let t = Text.Upper(Text.Trim([BoolText]))
			in if t = "TRUE" then true else if t = "FALSE" then false else null,
		type logical
	)
in
	#"Boolean From Text"
```

### Example 3: Apply Locale During Type Conversion

```powerquery
let
	Source = Excel.CurrentWorkbook(){[Name="RawData"]}[Content],
	#"Changed Type with Locale" = Table.TransformColumnTypes(
		Source,
		{{"AmountText", type number}, {"DateText", type date}},
		"en-US"
	)
in
	#"Changed Type with Locale"
```

### What Each Type Still Cannot Do Easily in Power Query

| Type    | Common Limitation                      | Better Approach                |
| ------- | -------------------------------------- | ------------------------------ |
| Text    | Cannot aggregate as numeric safely     | Parse to number first          |
| Number  | Cannot do calendar semantics by itself | Convert to date/datetime       |
| Date    | Hard to join against text keys         | Convert one side intentionally |
| Logical | Not descriptive for reporting labels   | Add mapped text column         |

### Suggested 60-Minute Power Query Flow

1. Import `RawData` and inspect inferred types.
2. Remove auto `Changed Type` step and rebuild intentionally.
3. Add three parsed columns: amount/date/boolean from text.
4. Add error-safe `try ... otherwise` logic.
5. Load to sheet and validate with formulas.

---

## Block 7 (15 min): Recap and Assessment

### Quick Check Questions

1. Why does `SUM` fail on many text numbers?
2. Why can `LEFT` on a date produce unexpected output?
3. Which conversion is safest for text numbers with locale differences?
4. In Power Query, when should you use `try ... otherwise`?

### Exit Criteria

Learners can:

1. Diagnose a type mismatch in under 2 minutes.
2. Choose the right function family for each data type.
3. Convert all four core types in both Excel formulas and Power Query.

---

## One-Page Cheat Sheet

### Best Function Families by Data Type

- Text: `LEFT`, `RIGHT`, `MID`, `TEXTSPLIT`, `TEXTBEFORE`, `TEXTAFTER`, `LEN`, `TRIM`, `SUBSTITUTE`, `TEXTJOIN`
- Number: `SUM`, `SUMIFS`, `AVERAGEIFS`, `ROUND`, `INT`, `MOD`, `ABS`, `CEILING`, `FLOOR`
- Date: `TODAY`, `NOW`, `DATE`, `YEAR`, `MONTH`, `DAY`, `EDATE`, `EOMONTH`, `WORKDAY`, `NETWORKDAYS`
- Boolean: `IF`, `IFS`, `AND`, `OR`, `NOT`, `XOR`, `FILTER`

### Most Useful Conversion Functions

- Text to Number: `VALUE`, `NUMBERVALUE`
- Number to Text: `TEXT`
- Text to Date: `DATEVALUE`
- Date to Text: `TEXT`
- Boolean to Number: `--` or `N`
- Number to Boolean: comparison (`<>0`, `>0`, etc.)

### Common Error Patterns

- `#VALUE!` after arithmetic on text
- Wrong totals because numeric-looking values are text
- Date math failures from mixed locale date strings
- Logical tests failing because booleans are stored as text

Use this guide as both a teaching plan and a production troubleshooting reference.
