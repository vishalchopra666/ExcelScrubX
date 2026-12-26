# TextTruncate

**Function:** `TextTruncate(text As String, length As Integer) As String`

## Description
Truncates text to a specified length, preserving the original text if its length is less than or equal to the specified length.

## Signature
```vba
Function TextTruncate(text As String, length As Integer) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to truncate    |
| `length`  | Integer| Desired maximum length    |

## Return Type
- **String**: The truncated or original text.

## Logic
1. Check if `Len(text) > length`.
2. If true → return `Left(text, length)`.
3. Otherwise → return `text` unchanged.

## Example
```
=TextTruncate("Hello World", 5)  → "Hello"
=TextTruncate("Hello World", 15) → "Hello World"
=TextTruncate("ABC", 2)          → "AB"
```

## Notes
- Uses `Len()` and `Left()`.
- Negative or zero length → returns empty string `""`.
- If length is larger than text length → returns original text.