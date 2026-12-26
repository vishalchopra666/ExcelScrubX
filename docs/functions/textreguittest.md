# TextRegexTest

**Function:** `TextRegexTest(text As String, regex As String) As Boolean`

## Description
Tests a text string against a regex pattern and returns TRUE/FALSE.

## Signature
```vba
Function TextRegexTest(text As String, regex As String) As Boolean
```

## Parameters
| Parameter | Type   | Description                |
|-----------|--------|---------------------------|
| `text`    | String | Input string              |
| `regex`   | String | Regex pattern             |

## Return Type
- **Boolean**: `TRUE` if pattern matches text, `FALSE` otherwise.

## Logic
1. Create `CreateObject("VBScript.RegExp")`.
2. Set `.Pattern = regex`, `.Global = False`, `.IgnoreCase = True`.
3. Return `.Test(text)`.

## Example
```
=TextRegexTest("abc123def", "[0-9]+")  → TRUE
=TextRegexTest("abcdef", "[0-9]+")     → FALSE
=TextRegexTest("ABC123", "[a-z]+")     → TRUE (case-insensitive)
```

## Notes
- Requires Microsoft VBScript Regular Expressions Runtime 5.5.
- Case-insensitive by default (`IgnoreCase = True`).
- Use `.Global = False` to test only first match.