# TextInsert

**Function:** `TextInsert(text As String, insertString As String, position As Integer) As Variant`

## Description
Inserts a string into another string at a specified position. Returns a value error (`CVErr(xlErrValue)`) if the position is invalid.

## Signature
```vba
Function TextInsert(text As String, insertString As String, position As Integer) As Variant
```

## Parameters
| Parameter  | Type   | Description               |
|------------|--------|---------------------------|
| `text`     | String | Original string           |
| `insertString`| String | String to insert         |
| `position` | Integer| Insertion position (1-based) |

## Return Type
- **Variant**: The modified string, or `CVErr(xlErrValue)` if position invalid.

## Logic
1. Check if `position < 1 Or position > Len(text) + 1`. If invalid → return `CVErr(xlErrValue)`.
2. Otherwise → return `Left(text, position - 1) & insertString & Mid(text, position)`.

## Example
```
=TextInsert("Hello World", "Beautiful ", 1)  → "Beautiful Hello World"
=TextInsert("Hello World", "and ", 7)       → "Hello and World"
=TextInsert("Hello", "x", 10)                → CVErr(xlErrValue)
```

## Notes
- Position can be up to `Len(text) + 1` (append at end).
- Wraps `Left()`, `Mid()`.
- Returns a VBA error value, not a string, for invalid position.