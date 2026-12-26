# TextCharAt

**Function:** `TextCharAt(text As String, position As Integer) As String`

## Description
Returns the character at the specified position in a string. Returns empty string if position is invalid.

## Signature
```vba
Function TextCharAt(text As String, position As Integer) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input string                |
| `position`| Integer| 1-based position to get character from |

## Return Type
- **String**: The character at `position`, or empty string `""` if invalid.

## Logic
1. Check if `position > 0 And position <= Len(text)`.
2. If true → return `Mid(text, position, 1)`.
3. Otherwise → return `""`.

## Example
```
=TextCharAt("Hello", 1)  → "H"
=TextCharAt("Hello", 5)  → "o"
=TextCharAt("Hello", 6)  → ""
=TextCharAt("Hello", 0)  → ""
```

## Notes
- Uses `Mid()` to extract single character.
- Position is 1-based (standard VBA convention).