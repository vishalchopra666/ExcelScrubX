# TextExtractGSTIN

**Function:** `TextExtractGSTIN(text As String, Optional index As Variant) As Variant`

## Description
Extracts GSTIN (Goods and Services Tax Identification Number) values from text using `GetPattern("GSTIN")`.

## Signature
```vba
Function TextExtractGSTIN(text As String, Optional index As Variant) As Variant
```

## Parameters
| Parameter   | Type          | Description                        |
|-------------|---------------|------------------------------------|
| `text`      | String        | Input text to search               |
| `index`     | Optional Variant| Index of GSTIN to extract (1-based) |

## Return Type
- **Variant**: GSTIN number(s) matching the pattern.

## Regex Pattern
```
[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[0-9]{1}[A-Z]{1}
```

## Notes
- Calls `GetPattern("GSTIN")` internally.
- Delegates to `TextRegexExtract`.
- Requires Microsoft VBScript Regular Expressions Runtime 5.5.