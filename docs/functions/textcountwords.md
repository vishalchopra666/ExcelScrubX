# TextCountWords

**Function:** `TextCountWords(text As String) As Integer`

## Description
Returns the number of words in `text`, split by spaces.

## Signature
```vba
Function TextCountWords(text As String) As Integer
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input text to count words |

## Return Type
- **Integer**: Number of space-separated tokens in `text`.

## Logic
1. Split `text` into array: `Split(text, " ")`.
2. Count elements: `UBound(words) - LBound(words) + 1`.

## Example
```
=TextCountWords("Hello World")  → 2
=TextCountWords("")             → 0
=TextCountWords("One Two Three") → 3
```

## Notes
- Empty string returns 0.
- Multiple consecutive spaces produce empty entries (counted as separate words if non-empty).