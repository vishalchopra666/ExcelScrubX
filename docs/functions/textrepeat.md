# TextRepeat

**Function:** `TextRepeat(text As String, n_times As Integer) As Variant`

## Description
Repeats the text n_times, separating repetitions with spaces. Returns a value error if n_times is not a valid positive integer.

## Signature
```vba
Function TextRepeat(text As String, n_times As Integer) As Variant
```

## Parameters
| Parameter   | Type   | Description               |
|-------------|--------|---------------------------|
| `text`      | String | Text to repeat            |
| `n_times`   | Integer| Number of repetitions (must be ≥ 1) |

## Return Type
- **Variant**: The repeated text with spaces between repetitions, or `CVErr(xlErrValue)` if n_times < 1.

## Logic
1. Check if `n_times < 1` → return `CVErr(xlErrValue)`.
2. Initialize result = "".
3. For i = 1 to n_times:
   - Append `text` to result.
   - If i < n_times, append a space after each repetition except the last.

## Example
```
=TextRepeat("ab", 3)  → "ab ab ab"
=TextRepeat("x", 1)   → "x"
=TextRepeat("x", 0)   → CVErr(xlErrValue)
=TextRepeat("x", -1)  → CVErr(xlErrValue)
```

## Notes
- Spaces are inserted between repetitions, not before the first or after the last.
- n_times must be ≥ 1; otherwise returns an error value.