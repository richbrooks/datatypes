# Excel Data Types: Student Guide

A focused reference for the four core Excel data types: recognize them, use them, and convert between them.

---

## The Four Core Types

### Text

- Strings, IDs, labels, and numbers stored as characters
- Default cell alignment: **left**
- Green triangle warning = number stored as text

### Number

- Integer, decimal, currency, percentage
- Default cell alignment: **right**
- Supports arithmetic directly without conversion

### Date

- Stored internally as a serial number (integer = days from epoch)
- Default cell alignment: **right** (same as numbers)
- Time is the fractional part — `0.5` = noon

### Boolean

- Only two values: `TRUE` or `FALSE`
- Default cell alignment: **center**
- Text `"TRUE"` is **not** the same as logical `TRUE`

---

## How to Identify a Data Type

```mermaid
flowchart TD
    A([Cell has a value]) --> B{Left-aligned?}
    B -- Yes --> C{Looks like a number or date?}
    C -- Yes --> D[⚠️ Text-stored number or date\nGreen triangle likely present]
    C -- No  --> E([Text])
    B -- No  --> F{Displays TRUE or FALSE?}
    F -- Yes --> G([Boolean])
    F -- No  --> H{Formatted as a date?}
    H -- Yes --> I([Date])
    H -- No  --> J([Number])
```

---

## Text

### Key Functions — Text

- **Extract by position** — `LEFT`, `RIGHT`, `MID`
- **Parse by delimiter** — `TEXTBEFORE`, `TEXTAFTER`, `TEXTSPLIT`
- **Clean** — `TRIM`, `CLEAN`, `SUBSTITUTE`
- **Search** — `SEARCH` _(case-insensitive)_, `FIND` _(case-sensitive)_, `EXACT`
- **Measure** — `LEN`
- **Build** — `TEXTJOIN`, `CONCAT`

### Choosing a Text Function

```mermaid
flowchart TD
    A([Work with text]) --> B{What do you need?}
    B --> C[Remove extra spaces]       --> C1[TRIM]
    B --> D[Get part of a string]      --> D1{Which part?}
    D1 --> D2[Before a delimiter]      --> D3[TEXTBEFORE]
    D1 --> D4[After a delimiter]       --> D5[TEXTAFTER]
    D1 --> D6[Split into many cells]   --> D7[TEXTSPLIT]
    D1 --> D8[Fixed character position]--> D9[LEFT / MID / RIGHT]
    B --> E[Replace characters]        --> E1[SUBSTITUTE]
    B --> F[Check if text is present]  --> F1[ISNUMBER + SEARCH]
    B --> G[Join values together]      --> G1[TEXTJOIN]
    B --> H[Count characters]          --> H1[LEN]
```

### What Text Cannot Do (and Fixes)

| Attempted Action                  | Problem                 | Fix                                    |
| --------------------------------- | ----------------------- | -------------------------------------- |
| `SUM` on text numbers             | Returns `0` silently    | Convert with `VALUE()` first           |
| Date arithmetic on text date      | `#VALUE!` error         | Convert with `DATEVALUE()` first       |
| `COUNTIF` matching logical `TRUE` | Returns `0`             | Convert text booleans to real booleans |
| `LEFT(date,4)` to read year       | Returns serial fragment | Use `YEAR(date)` instead               |

---

## Numbers

### Key Functions — Numbers

- **Aggregate** — `SUM`, `SUMIFS`, `AVERAGE`, `AVERAGEIFS`, `COUNT`, `COUNTIFS`
- **Round** — `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`
- **Bucket** — `CEILING`, `FLOOR`, `MROUND`
- **Math** — `ABS`, `MOD`, `POWER`, `SQRT`
- **Range** — `MIN`, `MAX`, `MEDIAN`, `PERCENTILE`

### Choosing a Rounding Function

```mermaid
flowchart TD
    A([Round a number]) --> B{Which direction?}
    B --> C[Nearest value]   --> D{To what precision?}
    D --> E[Decimal places]  --> F[ROUND value, decimals]
    D --> G[A multiple — 5 or 100] --> H[MROUND value, multiple]
    B --> I[Always up]       --> J[ROUNDUP  or  CEILING]
    B --> K[Always down]     --> L[ROUNDDOWN  or  FLOOR  or  INT]
```

### What Numbers Cannot Do (and Fixes)

| Attempted Action                     | Problem                           | Fix                                         |
| ------------------------------------ | --------------------------------- | ------------------------------------------- |
| Store a leading-zero ID like `00123` | Drops zeros → `123`               | Use `TEXT(n,"00000")` or pre-format as text |
| Serve as a readable label            | `1000000` is hard to scan         | `TEXT(n,"#,##0")`                           |
| Be used as a date without intent     | `EOMONTH(n,1)` gives wrong answer | Convert via `DATE()` explicitly             |

---

## Dates

### Key Functions — Dates

- **Today / Now** — `TODAY()`, `NOW()`
- **Build** — `DATE(year, month, day)`
- **Extract** — `YEAR`, `MONTH`, `DAY`, `WEEKDAY`
- **Move forward** — `EDATE` _(months)_, `WORKDAY` _(business days)_
- **End of month** — `EOMONTH(date, months_offset)`
- **Measure gap** — `NETWORKDAYS`, `DATEDIF`

### Date Arithmetic at a Glance

```mermaid
flowchart LR
    S([Start Date])
    S -->|+ n days| A([Future calendar date])
    S -->|EDATE +n months| B([Same day, later month])
    S -->|EOMONTH 0| C([Last day of same month])
    S -->|WORKDAY +n| D([n business days later])
    S -->|NETWORKDAYS to end| E([Workday count])
    S -->|DATEDIF to end, unit| F([Years / Months / Days gap])
```

### What Dates Cannot Do (and Fixes)

| Attempted Action         | Problem                          | Fix                       |
| ------------------------ | -------------------------------- | ------------------------- |
| `LEFT(date, 4)` for year | Returns part of serial string    | `YEAR(date)`              |
| Date math on a text date | `#VALUE!`                        | `DATEVALUE()` first       |
| Use a date as a join key | Shows as serial number in output | `TEXT(date,"yyyy-mm-dd")` |

---

## Booleans

### Key Functions — Booleans

- **Branch** — `IF`, `IFS`, `SWITCH`
- **Combine tests** — `AND`, `OR`, `NOT`, `XOR`
- **Error-proof** — `IFERROR`, `IFNA`
- **Filter array** — `FILTER`

### Logical Test Patterns

| Goal                         | Formula                             |
| ---------------------------- | ----------------------------------- |
| Both conditions must be true | `=AND(test1, test2)`                |
| Either condition is enough   | `=OR(test1, test2)`                 |
| Invert a condition           | `=NOT(test)`                        |
| Multiple branches            | `=IFS(t1,v1, t2,v2, TRUE, default)` |
| Boolean → number (1 or 0)    | `=--D2`                             |
| Boolean → readable label     | `=IF(D2,"Active","Inactive")`       |

### What Booleans Cannot Do (and Fixes)

| Attempted Action                   | Problem                           | Fix                                          |
| ---------------------------------- | --------------------------------- | -------------------------------------------- |
| Represent a third state (unknown)  | Only `TRUE` / `FALSE`             | Use blank or `NA()` for unknown              |
| Match text `"TRUE"` in logic tests | Logic test fails                  | Map text values to real booleans             |
| Arithmetic as a metric             | Coerces to 1/0, intent is unclear | Map to numbers explicitly before aggregating |

---

## Type Conversions

### All Conversion Paths

```mermaid
graph LR
    T([Text])
    N([Number])
    D([Date])
    B([Boolean])

    T -->|VALUE / NUMBERVALUE| N
    T -->|DATEVALUE| D
    T -->|IF + UPPER test| B

    N -->|TEXT n, format| T
    N -->|DATE serial math| D
    N -->|comparison — n<>0| B

    D -->|TEXT d, format| T
    D -->|N  or  double-negative| N
    D -->|date comparison| B

    B -->|IF b,TRUE,FALSE| T
    B -->|double-negative| N
    B -->|IF b, date, blank| D
```

### Conversion Formula Reference

| From    | To                 | Formula                                                                 |
| ------- | ------------------ | ----------------------------------------------------------------------- |
| Text    | Number             | `=IFERROR(VALUE(TRIM(E2)), 0)`                                          |
| Text    | Number (locale)    | `=NUMBERVALUE(E2, ".", ",")`                                            |
| Text    | Date               | `=IFERROR(DATEVALUE(TRIM(F2)), "")`                                     |
| Text    | Boolean (flexible) | `=LET(x,UPPER(TRIM(G2)), IF(x="TRUE",TRUE, IF(x="FALSE",FALSE, NA())))` |
| Number  | Text (currency)    | `=TEXT(B2,"$#,##0.00")`                                                 |
| Number  | Boolean            | `=B2<>0`                                                                |
| Date    | Text (ISO)         | `=TEXT(C2,"yyyy-mm-dd")`                                                |
| Date    | Number (serial)    | `=N(C2)`                                                                |
| Date    | Boolean            | `=C2>=TODAY()`                                                          |
| Boolean | Number             | `=--D2`                                                                 |
| Boolean | Text               | `=IF(D2,"TRUE","FALSE")`                                                |

### Defensive Pattern: Always Wrap Conversions

```
=IFERROR( conversion_formula , fallback_value )
```

- Fallback for numbers → `0` or `null`
- Fallback for dates → `""` (empty)
- Fallback for booleans → `NA()` so errors are visible

---

## Power Query Types

### Core Type Map

| UI Label       | M Type          | Use For              |
| -------------- | --------------- | -------------------- |
| Text           | `type text`     | IDs, labels, codes   |
| Whole Number   | `Int64.Type`    | Counts, foreign keys |
| Decimal Number | `type number`   | Measures, amounts    |
| Fixed Decimal  | `Currency.Type` | Financial values     |
| Date           | `type date`     | Calendar dates only  |
| Date/Time      | `type datetime` | Timestamps           |
| True/False     | `type logical`  | Flags, filters       |

### Power Query Type Enforcement Flow

```mermaid
flowchart TD
    A([Import source table]) --> B[Delete auto Changed Type step]
    B --> C[TransformColumnTypes — set all types explicitly]
    C --> D{Text columns need parsing?}
    D -- No  --> G([Load to worksheet])
    D -- Yes --> E[AddColumn with try...otherwise null]
    E --> F{Many nulls after parsing?}
    F -- No  --> G
    F -- Yes --> H[Check source format or add locale param]
    H --> E
```

### Safe Parsing in M

| Goal                | M Expression                                                                                               |
| ------------------- | ---------------------------------------------------------------------------------------------------------- |
| Text → number       | `try Number.FromText([col]) otherwise null`                                                                |
| Text → date         | `try Date.FromText([col], "en-US") otherwise null`                                                         |
| Text → boolean      | `let t = Text.Upper(Text.Trim([col])) in if t = "TRUE" then true else if t = "FALSE" then false else null` |
| Set locale globally | Third argument of `Table.TransformColumnTypes(src, types, "en-US")`                                        |

---

## Diagnostic Checklist

When a formula gives wrong results or errors, check in this order:

### Step 1 — Confirm the actual type

- Number left-aligned → stored as text
- Date displaying as a plain integer → not formatted as Date type

### Step 2 — Match function to type

- `SUM` on text numbers = **silent `0`** — not an error
- `YEAR()` on a text date = `#VALUE!`

### Step 3 — Check for locale / format mismatch

- `03/04/2026` — March 4 or April 3?
- Decimal separator: `1.200` vs `1,200`

### Step 4 — Verify boolean is real, not text

- `"TRUE"` (left-aligned, text) ≠ `TRUE` (center-aligned, logical)

---

## Quick Reference

### Functions by Type

| Type    | Core Functions                                                                                          |
| ------- | ------------------------------------------------------------------------------------------------------- |
| Text    | `TRIM` `LEFT` `MID` `RIGHT` `TEXTBEFORE` `TEXTAFTER` `TEXTSPLIT` `SUBSTITUTE` `TEXTJOIN` `LEN` `SEARCH` |
| Number  | `SUM` `SUMIFS` `AVERAGE` `AVERAGEIFS` `ROUND` `INT` `ABS` `MOD` `CEILING` `FLOOR` `MIN` `MAX`           |
| Date    | `TODAY` `DATE` `YEAR` `MONTH` `DAY` `EDATE` `EOMONTH` `WORKDAY` `NETWORKDAYS` `DATEDIF`                 |
| Boolean | `IF` `IFS` `AND` `OR` `NOT` `XOR` `IFERROR` `FILTER`                                                    |

### Conversion Matrix (To →, From ↓)

|               | → Text | → Number | → Date          | → Boolean       |
| ------------- | ------ | -------- | --------------- | --------------- |
| **Text →**    | —      | `VALUE`  | `DATEVALUE`     | `IF+UPPER`      |
| **Number →**  | `TEXT` | —        | serial + `DATE` | `<>0`           |
| **Date →**    | `TEXT` | `N`      | —               | date comparison |
| **Boolean →** | `IF`   | `--`     | `IF+date`       | —               |
