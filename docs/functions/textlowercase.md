# TextLowerCase

**Function:** `TextLowerCase(text As String) As String`

## Description
Converts text to lowercase using VBA's built-in `LCase` function.

## Signature
```vba
Function TextLowerCase(text As String) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to convert     |

## Return Type
- **String**: The lowercase version of `text`.

## Logic
- `TextLowerCase = LCase(text)`

## Example
```
=TextLowerCase("Hello World")  → "hello world"
=TextLowerCase("ABC")          → "abc"
=TextLowerCase("123")          → "123"
```

## Notes
- Wraps VBA `LCase()`.
- Numbers and symbols are unaffected.