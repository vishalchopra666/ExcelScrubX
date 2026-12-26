# TextWordAtPosition

**Function:** `TextWordAtPosition(text As String, position As Integer) As Variant`

## Description
Returns the word at the specified position in a text string, split by spaces as delimiter. Returns `xlErrValue` if position is invalid (less than 1 or greater than number of words + 1).

## Signature
```vba
Function TextWordAtPosition(text As String, position As Integer) As Variant
```

## Parameters
| Parameter | Type   | Description                          |
|-----------|--------|--------------------------------------|
| `text`    | String | Input text to process                |
| `position`| Integer| Position within the array of words (0-indexed in code, but checked as 1-based) |

## Return Type
- **Variant**: The word at the given position, or `CVErr(xlErrValue)` if out of range.

## Logic
1. Split `text` into an array `words` using space as delimiter: `Split(text, " ")`.
2. Check if `position < 1 Or position > UBound(words) + 1`. If true → return `CVErr(xlErrValue)`.
3. Otherwise → return `words(position - 1)` (adjusting for 0-based indexing).

## Edge Cases
- Empty input (`text = ""`) → returns `CVErr(xlErrValue)` because `Split("", " ")` yields empty array.
- Position beyond last word → returns `CVErr(xlErrValue)`.
- Negative positions → returns `CVErr(xlErrValue)`.

## Example
```
=TextWordAtPosition("hello world", 1)  → "hello"
=TextWordAtPosition("hello world", 2)  → "world"
=TextWordAtPosition("hello world", 5)  → CVErr(xlErrValue)
```

## Notes
- Uses VBA `Split()` and `UBound()`.
- Requires standard VBA environment; no external dependencies.