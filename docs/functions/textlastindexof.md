# TextLastIndexOf

**Function:** `TextLastIndexOf(text As String, substring As String) As Integer`

## Description
Returns the index position (1-based) of the last occurrence of a substring within a string, or 0 if not found.

## Signature
```vba
Function TextLastIndexOf(text As String, substring As String) As Integer
```

## Parameters
| Parameter  | Type   | Description               |
|------------|--------|---------------------------|
| `text`     | String | Input string              |
| `substring`| String | Substring to find         |

## Return Type
- **Integer**: 1-based index of last occurrence, or 0 if not found.

## Logic
1. Initialize `position = 0`.
2. Loop while true:
   - Find next occurrence: `nextPos = InStr(position + 1, text, substring)`.
   - If `nextPos > 0`, set `position = nextPos`.
   - Else break.
3. Return `position`.

## Example
```
=TextLastIndexOf("Hello World Hello", "Hello")  → 12
=TextLastIndexOf("Hello World", "xyz")        → 0
=TextLastIndexOf("a a a", "a")                  → 5
```

## Notes
- Uses iterative `InStr()` search.
- Returns 0 if no matches found.
- 1-based indexing.