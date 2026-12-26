# TextSlugify

**Function:** `TextSlugify(text As String) As String`

## Description
Converts a text string to a slug — lowercase words separated by hyphens.

## Signature
```vba
Function TextSlugify(text As String) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to convert     |

## Return Type
- **String**: The slugified string (lowercase words joined by hyphens).

## Logic
1. Split `text` into words: `Split(text, " ")`.
2. Convert each word to lowercase.
3. Join words with hyphens (`"-"`).

## Example
```
=TextSlugify("Hello World")   → "hello-world"
=TextSlugify("Data Cleaning") → "data-cleaning"
=TextSlugify("A B C")         → "a-b-c"
```

## Notes
- First word uses lowercase only; subsequent words are joined with `-`.
- Non-letter characters within words are preserved (only spaces are delimiters).