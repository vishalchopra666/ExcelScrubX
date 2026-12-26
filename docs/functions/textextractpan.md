# TextExtractPAN

**Function:** `TextExtractPAN(text As String, Optional index As Variant) As Variant`

## Description
Extracts PAN (Permanent Account Number) values from text using `GetPattern("PAN")`.

## Signature
```vba
Function TextExtractPAN(text As String, Optional index As Variant) As Variant
```

## Parameters
| Parameter   | Type          | Description                        |
|-------------|---------------|------------------------------------|
| `text`      | String        | Input text to search               |
| `index`     | Optional Variant| Index of PAN to extract (1-based) |

## Return Type
- **Variant**: PAN number(s) matching the pattern.

## Regex Pattern
```
[A-Z]{5}[0-9]{4}[A-Z]{1}$
```

## Example
```
=TextExtractPAN("PAN: ABCDE1234F")  → "ABCDE1234F"
```

## Notes
- Calls `GetPattern("PAN")` internally.
- Delegates to `TextRegexExtract`.
- Requires Microsoft VBScript Regular Expressions Runtime 5.5.