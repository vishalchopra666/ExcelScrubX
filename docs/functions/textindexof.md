# TextIndexOf

**Function:** `TextIndexOf(text As String, substring As String) As Integer`

## Description
Returns the index position (1-based) of the first occurrence of a substring within a string, or 0 if not found.

## Signature
```vba
Function TextIndexOf(text As String, substring As String) As Integer
```

## Parameters
| Parameter  | Type   | Description               |
|------------|--------|---------------------------|
| `text`     | String | Input string              |
| `substring`| String | Substring to find         |

## Return Type
- **Integer**: 1-based index of first occurrence, or 0 if not found.

## Logic
- `TextIndexOf = InStr(1, text, substring)`

## Example
```
=TextIndexOf("Hello World", "World")  → 7
=TextIndexOf("Hello World", "xyz")   → 0
=TextIndexOf("abc abc", "abc")       → 1
```

## Notes
- Wraps VBA `InStr()`.
- Returns 0 when substring is not found.
- Position is 1-based (Excel convention).