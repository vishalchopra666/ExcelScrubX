# TextExtractTAN

**Function:** `TextExtractTAN(text As String, Optional index As Variant) As Variant`

## Description
Extracts TAN (Tax Deduction Account Number) values from text using `GetPattern("TAN")`.

## Signature
```vba
Function TextExtractTAN(text As String, Optional index As Variant) As Variant
```

## Parameters
| Parameter   | Type          | Description                        |
|-------------|---------------|------------------------------------|
| `text`      | String        | Input text to search               |
| `index`     | Optional Variant| Index of TAN to extract (1-based) |

## Return Type
- **Variant**: TAN number(s) matching the pattern.

## Regex Pattern
```
[A-Z]{4}[0-9]{5}[A-Z]{1}
```

## Notes
- Calls `GetPattern("TAN")` internally.
- Delegates to `TextRegexExtract`.
- Requires Microsoft VBScript Regular Expressions Runtime 5.5.