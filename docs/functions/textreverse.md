# TextReverse

**Function:** `TextReverse(text As String) As String`

## Description
Reverses the input text using VBA's built-in `StrReverse` function.

## Signature
```vba
Function TextReverse(text As String) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to reverse     |

## Return Type
- **String**: The reversed version of `text`.

## Logic
- `TextReverse = StrReverse(text)`

## Example
```
=TextReverse("Hello")     → "olleH"
=TextReverse("abc")       → "cba"
=TextReverse("")          → ""
```

## Notes
- Wraps VBA `StrReverse()`.
- Empty string returns empty string.
- Reverses all characters, including spaces and punctuation.