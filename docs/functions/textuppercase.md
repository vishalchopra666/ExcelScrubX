# TextUpperCase

**Function:** `TextUpperCase(text As String) As String`

## Description
Converts text to uppercase using VBA's built-in `UCase` function.

## Signature
```vba
Function TextUpperCase(text As String) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to convert     |

## Return Type
- **String**: The uppercase version of `text`.

## Logic
- `TextUpperCase = UCase(text)`

## Example
```
=TextUpperCase("Hello World")   → "HELLO WORLD"
=TextUpperCase("abc")           → "ABC"
=TextUpperCase("123")           → "123"
```

## Notes
- Wraps VBA `UCase()`.
- Numbers and symbols are unaffected.