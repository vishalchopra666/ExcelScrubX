# TextReplace

**Function:** `TextReplace(text As String, old_text As String, new_text As String, Optional position As Variant) As String`

## Description
Replaces text in a string. Without the `position` argument, replaces all occurrences of `old_text` with `new_text`. With `position`, replaces only the nth occurrence.

## Signature
```vba
Function TextReplace(text As String, old_text As String, new_text As String, Optional position As Variant) As String
```

## Parameters
| Parameter  | Type          | Description                        |
|------------|---------------|------------------------------------|
| `text`     | String      | Original string                     |
| `old_text` | String      | Substring to search/replace       |
| `new_text` | String      | Replacement string              |
| `position` | Optional Variant| Occurrence number to replace (1-based) |

## Return Type
- **String**: The modified string after replacement.

## Logic
1. If `position` is missing (`IsMissing(position)`):
   - Use VBA's built-in `Replace(text, old_text, new_text)` to replace all occurrences.
2. If `position` is provided:
   - Use `InStr()` to find the nth occurrence of `old_text`.
   - Loop from 1 to `position`, moving start position forward each iteration.
   - If found at startPos → replace that specific occurrence:
     `Left(text, startPos - 1) & new_text & Mid(text, startPos + Len(old_text))`
   - If not found → return original `text`.

## Example
```
=TextReplace("hello world hello", "hello", "hi")          → "hi world hi" (replace all)
=TextReplace("hello world hello", "hello", "hi", 1)      → "hi world hello" (first occurrence only)
=TextReplace("hello world hello", "hello", "hi", 2)      → "hello world hi" (second occurrence only)
=TextReplace("hello hello hello", "hello", "x", 3)       → "hello hello x"
```

## Notes
- Without `position`, uses VBA `Replace()` with default behavior (case-insensitive, all matches).
- If `position` is out of range, returns original text.
- Case-sensitive in position-based replacement.