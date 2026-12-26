# TextSubstring

**Function:** `TextSubstring(text As String, start_position As Integer, Optional length As Variant) As String`

## Description
Returns a substring from `text`, starting at `start_position`. If `length` is provided, returns that many characters; otherwise returns from `start_position` to end of string.

## Signature
```vba
Function TextSubstring(text As String, start_position As Integer, Optional length As Variant) As String
```

## Parameters
| Parameter  | Type          | Description                            |
|------------|---------------|----------------------------------------|
| `text`     | String        | Original string                        |
| `start_position`| Integer | Starting position (1-based)           |
| `length`   | Optional Variant| Number of characters to extract    |

## Return Type
- **String**: The extracted substring.

## Logic
1. If `length` is missing (`IsMissing(length)`):
   - Return `Mid(text, start_position)` (from position to end).
2. If `length` is provided:
   - Return `Mid(text, start_position, length)`.

## Example
```
=TextSubstring("beach", 2)               → "each"
=TextSubstring("beach", 2, 3)            → "eac"
=TextSubstring("Hello World", 7, 5)      → "World"
=TextSubstring("Hello", 10)              → "" (position beyond length)
```

## Notes
- Uses VBA `Mid()`.
- Start position is 1-based.
- If `start_position > Len(text)`, returns empty string.
- If `length` exceeds remaining characters, returns to end of string.