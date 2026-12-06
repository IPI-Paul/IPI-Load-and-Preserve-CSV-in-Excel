# Excel Filtering

```excel
=LET(
  src, OFFSET(Sheet1!$($colLetter)2,,, COUNTA(Sheet1!$($colLetter):$colLetter) - 1, 1),
  vals, UNIQUE(FILTER(src, UPPER(src) > "")),
  allNumeric, AND(IFERROR(ISNUMBER(--vals), FALSE)),
  hasLeading, OR((LEFT(vals, 1) = "0") * (LEN(vals) >  1)),
  isNumeric, AND(allNumeric, NOT(hasLeading)),
  sorted, IF(
    isNumeric,
    SORTBY(vals, --vals, -1),
    IF(
      AND(allNumeric, hasLeading),
      SORT(vals, 1, 1),
      SORT(vals, 1, -1)
    )
  ),
  res, INDEX(sorted, SEQUENCE(50,,1)),
  TEXTJOIN("|", TRUE, IFERROR(res, ""))
)
```
