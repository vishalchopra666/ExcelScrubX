# TextCapitalize

**Function:** `TextCapitalize(text As String) As String`

## Description
Capitalizes the first letter of each word in a string, preserving the rest as lowercase.

## Signature
```vba
Function TextCapitalize(text As String) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to capitalize  |

## Return Type
- **String**: Each word's first character uppercase, others lowercase.

## Logic
1. Split `text` into words: `Split(text, " ")`.
2. Loop through all words (including index 0).
3. For each word: prepend `UCase(first_char)`, append `LCase(rest_of_word)` and a trailing space.
4. Trim trailing whitespace before returning.

## Example
```
=TextCapitalize("hello world")   → "Hello World"
=TextCapitalize("the quick brown fox") → "The Quick Brown Fox"
=TextCapitalize("")             → ""
```

## Notes
- Handles empty input gracefully.
- Preserves original spacing between words by adding a space after each processed word.