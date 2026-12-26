# TextRegexSearch

**Function:** `TextRegexSearch(text As String, pattern As String) As Variant`

## Description
Searches for the first occurrence of a regex pattern and returns its start position.

## Signature
```vba
Function TextRegexSearch(text As String, pattern As String) As Variant
```

## Parameters
| Parameter | Type   | Description                |
|-----------|--------|---------------------------|
| `text`    | String | Input string              |
| `pattern` | String | Regex pattern             |

## Return Type
- **Variant**: 0-based start position of first match, or `FALSE` if no match.

## Logic
1. Create `CreateObject("VBScript.RegExp")`.
2. Set `.Pattern = pattern`, `.Global = False`, `.IgnoreCase = True`.
3. Execute: `matches = regExObj.Execute(text)`.
4. If `matches.Count > 0` → return `matches(0).FirstIndex`.
5. Else → return `FALSE`.

## Example
```
=TextRegexSearch("hello world", "world")  → 6 (1-based converted to 0-based? Actually InStr uses 1-based)
=TextRegexSearch("hello world", "xyz")    → FALSE
```

## Notes
- Wraps VBA RegExp.
- Position is FirstIndex (0-based in RegExp, may need conversion if expecting Excel style).
- Returns FALSE explicitly if no match.