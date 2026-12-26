# TextRegexExtract

**Function:** `TextRegexExtract(text As String, pattern As String, Optional index As Variant) As Variant`

## Description
Extracts matches from text using VBScript RegExp. Without index, returns all matches comma-separated. With index, returns match at that position (1-based).

## Signature
```vba
Function TextRegexExtract(text As String, pattern As String, Optional index As Variant) As Variant
```

## Parameters
| Parameter   | Type          | Description                        |
|-------------|---------------|------------------------------------|
| `text`      | String        | Input string                       |
| `pattern`   | String        | Regex pattern                      |
| `index`     | Optional Variant| Index of occurrence to extract (1-based) |

## Return Type
- **Variant**: Comma-separated list of all match values, or single match at given index.

## Logic
1. Create `CreateObject("VBScript.RegExp")`.
2. Set `.Pattern = pattern`, `.Global = True`, `.IgnoreCase = True`.
3. Execute: `matches = regExObj.Execute(text)`.
4. If index missing → join all `matches(i).Value` with commas, remove trailing comma.
5. If index provided:
   - If `matches.Count > index` → return `matches(index).Value`.
   - Else → return `CVErr(xlErrValue)`.

## Example
```
=TextRegexExtract("abc123def456", "[0-9]+") → "123,456"
=TextRegexExtract("abc123def456", "[0-9]+", 1) → "123"
=TextRegexExtract("abc123def456", "[0-9]+", 2) → "456"
```

## Notes
- Requires Microsoft VBScript Regular Expressions Runtime 5.5.
- Returns empty string if no matches and index missing.
- Global mode extracts all occurrences.