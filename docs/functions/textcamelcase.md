# TextCamelCase

**Function:** `TextCamelCase(text As String) As String`

## Description
Converts a text string to camelCase format — first word lowercase, each subsequent word capitalized (first letter uppercase, rest lowercase), joined without spaces.

## Signature
```vba
Function TextCamelCase(text As String) As String
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to convert     |

## Return Type
- **String**: The camelCase version of the input.

## Logic
1. Split `text` into words: `Split(text, " ")`.
2. Convert first word to lowercase: `LCase(words(0))`.
3. Loop through remaining words and append: first letter uppercase (`UCase(Left(word, 1))`), rest lowercase (`LCase(Mid(word, 2))`).
4. Return concatenated result.

## Example
```
=TextCamelCase("Hello World")        → "helloWorld"
=TextCamelCase("ONE TWO Three")      → "oneTwoThree"
=TextCamelCase("a b c d")            → "aBCd"
```

## Notes
- Assumes words are separated by single spaces.
- Empty string → returns empty string `""`.
- Single word → returns lowercase version of that word.