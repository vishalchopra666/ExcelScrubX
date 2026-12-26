# TextSnakeCase

**Function:** `TextSnakeCase(text As String) As String`

## Description
Converts text to snake_case — lowercase words separated by underscores.

## Signature
```vba
Function TextSnakeCase(text As String) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to convert     |

## Return Type
- **String**: snake_case version of the input.

## Logic
1. Split `text` into words: `Split(text, " ")`.
2. First word → `LCase(words(0))`.
3. Subsequent words → append `"_" & LCase(words(i))`.

## Example
```
=TextSnakeCase("Hello World")        → "hello_world"
=TextSnakeCase("Get JSON Data")      → "get_json_data"
=TextSnakeCase("UPPER CASE")         → "upper_case"
```

## Notes
- Assumes words separated by spaces.
- First word lowercase, subsequent words lowercase with `_` separator.