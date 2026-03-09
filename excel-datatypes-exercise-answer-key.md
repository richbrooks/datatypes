# Excel Data Types: Exercise Answer Key

This file is a companion to `excel-datatypes.md`.
Use it with `RawData.csv`.

## Setup Answers

1. Import `RawData.csv` into Excel.
2. Convert the imported range to a table and name it `RawData`.
3. Confirm these native types for the clean columns:

- `AmountNum` as Number
- `OrderDate` as Date
- `ActiveFlag` as Boolean/Logical

## Text Exercises: Answers

1. Clean leading/trailing spaces from SKU:

```excel
=TRIM([@SKUText])
```

2. Standardize SKU to uppercase:

```excel
=UPPER(TRIM([@SKUText]))
```

3. Extract SKU prefix before hyphen:

```excel
=IFERROR(TEXTBEFORE(TRIM([@SKUText]),"-"),TRIM([@SKUText]))
```

4. Extract SKU suffix after hyphen:

```excel
=IFERROR(TEXTAFTER(TRIM([@SKUText]),"-"),"")
```

5. Extract only digits from mixed SKU text:

```excel
=LET(x,TRIM([@SKUText]),chars,MID(x,SEQUENCE(LEN(x)),1),TEXTJOIN("",TRUE,IF(ISNUMBER(--chars),chars,"")))
```

6. Case-insensitive search for `AX`:

```excel
=ISNUMBER(SEARCH("AX",[@SKUText]))
```

## Number Exercises: Answers

1. Round to 2 decimals:

```excel
=ROUND([@AmountNum],2)
```

2. Absolute value:

```excel
=ABS([@AmountNum])
```

3. Thousand bucket:

```excel
=FLOOR([@AmountNum],1000)
```

4. Sum of active records:

```excel
=SUMIFS(RawData[AmountNum],RawData[ActiveFlag],TRUE)
```

5. Average of positive amounts:

```excel
=AVERAGEIFS(RawData[AmountNum],RawData[AmountNum],">0")
```

6. Count of active and positive rows:

```excel
=COUNTIFS(RawData[ActiveFlag],TRUE,RawData[AmountNum],">0")
```

## Date Exercises: Answers

1. Days since order:

```excel
=TODAY()-[@OrderDate]
```

2. End-of-month date:

```excel
=EOMONTH([@OrderDate],0)
```

3. Weekday name:

```excel
=TEXT([@OrderDate],"dddd")
```

4. Add 30 days:

```excel
=[@OrderDate]+30
```

5. Workdays since order:

```excel
=NETWORKDAYS([@OrderDate],TODAY())
```

6. Age bucket:

```excel
=IFS(TODAY()-[@OrderDate]<=30,"0-30",TODAY()-[@OrderDate]<=90,"31-90",TRUE,"90+")
```

## Boolean Exercises: Answers

1. Label active/inactive:

```excel
=IF([@ActiveFlag],"Active","Inactive")
```

2. Active and positive amount:

```excel
=AND([@ActiveFlag],[@AmountNum]>0)
```

3. Inactive or negative amount:

```excel
=OR(NOT([@ActiveFlag]),[@AmountNum]<0)
```

4. Boolean to number:

```excel
=--[@ActiveFlag]
```

5. Active rows only (dynamic array):

```excel
=FILTER(RawData,RawData[ActiveFlag]=TRUE)
```

## Conversion Exercises: Answers

1. Parse `AmountText` to number (handles currency symbols, spaces, parentheses, and mixed separators):

```excel
=LET(raw,UPPER(TRIM([@AmountText])),x,SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(raw,"$",""),"%",""),"(","-"),")",""),y,SUBSTITUTE(x," ",""),commas,LEN(y)-LEN(SUBSTITUTE(y,",","")),n,IF(ISNUMBER(SEARCH(".",y)),NUMBERVALUE(y,".",","),IF(commas>1,NUMBERVALUE(y,".",","),NUMBERVALUE(y,",","."))),IFERROR(n,NA()))
```

2. Parse `DateText` to date (tries direct parse, normalized separators, then serial number):

```excel
=LET(x,TRIM([@DateText]),IFERROR(DATEVALUE(x),IFERROR(DATEVALUE(SUBSTITUTE(SUBSTITUTE(x,".","/"),"-","/")),IFERROR(DATE(1899,12,30)+VALUE(x),NA()))))
```

3. Parse `BoolText` to logical:

```excel
=LET(x,UPPER(TRIM([@BoolText])),IF(OR(x="TRUE",x="YES",x="Y",x="1",x="T"),TRUE,IF(OR(x="FALSE",x="NO",x="N",x="0",x="F"),FALSE,NA())))
```

4. Number to formatted text:

```excel
=TEXT([@AmountNum],"$#,##0.00")
```

5. Date to ISO text:

```excel
=TEXT([@OrderDate],"yyyy-mm-dd")
```

6. Boolean to text:

```excel
=IF([@ActiveFlag],"TRUE","FALSE")
```

7. Date to serial number:

```excel
=N([@OrderDate])
```

8. Text to boolean (strict TRUE/FALSE only):

```excel
=IF(UPPER(TRIM([@BoolText]))="TRUE",TRUE,IF(UPPER(TRIM([@BoolText]))="FALSE",FALSE,NA()))
```

## Validation Answers

1. Count amount parse errors (if `AmountParsed` uses `NA()` for failures):

```excel
=SUM(--ISNA(RawData[AmountParsed]))
```

2. Count date parse errors:

```excel
=SUM(--ISNA(RawData[DateParsed]))
```

3. Count boolean parse errors:

```excel
=SUM(--ISNA(RawData[BoolParsed]))
```

## Power Query Answer (Reference Query)

Use this query as a reference answer for the Power Query block.

```powerquery
let
    Source = Excel.CurrentWorkbook(){[Name="RawData"]}[Content],
    #"Changed Base Types" = Table.TransformColumnTypes(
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
    ),

    ParseAmount = (t as nullable text) as nullable number =>
        let
            txt0 = if t = null then null else Text.Upper(Text.Trim(t)),
            txt1 = if txt0 = null or txt0 = "" then null else Text.Replace(Text.Replace(Text.Replace(Text.Replace(Text.Replace(txt0, "$", ""), "%", ""), "(", "-"), ")", ""), " ", ""),
            commaCount = if txt1 = null then 0 else Text.Length(txt1) - Text.Length(Text.Replace(txt1, ",", "")),
            parsed = if txt1 = null then null else try if Text.Contains(txt1, ".") then Number.FromText(txt1, "en-US") else if commaCount > 1 then Number.FromText(Text.Replace(txt1, ",", ""), "en-US") else Number.FromText(Text.Replace(txt1, ",", "."), "en-US") otherwise null
        in
            parsed,

    ParseDate = (t as nullable text) as nullable date =>
        let
            txt = if t = null then null else Text.Trim(t),
            parsed = if txt = null or txt = "" then null else try Date.FromText(txt, "en-US") otherwise try Date.FromText(txt, "en-GB") otherwise try Date.From(Number.FromText(txt, "en-US")) otherwise null
        in
            parsed,

    ParseBool = (t as nullable text) as nullable logical =>
        let
            txt = if t = null then null else Text.Upper(Text.Trim(t)),
            parsed = if List.Contains({"TRUE", "YES", "Y", "1", "T"}, txt) then true else if List.Contains({"FALSE", "NO", "N", "0", "F"}, txt) then false else null
        in
            parsed,

    #"Added AmountParsed" = Table.AddColumn(#"Changed Base Types", "AmountParsed", each ParseAmount([AmountText]), type number),
    #"Added DateParsed" = Table.AddColumn(#"Added AmountParsed", "DateParsed", each ParseDate([DateText]), type date),
    #"Added BoolParsed" = Table.AddColumn(#"Added DateParsed", "BoolParsed", each ParseBool([BoolText]), type logical)
in
    #"Added BoolParsed"
```
