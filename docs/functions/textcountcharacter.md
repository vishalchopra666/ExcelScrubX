# TextCountCharacter

**Function:** `TextCountCharacter(text As String) As Integer`

## Description
Returns the length of the text (number of characters), equivalent to `Len()`.

## Signature
```vba
Function TextCountCharacter(text As String) As Integer
```

## Parameters
| Parameter | Type   | Description               |
|-----------|--------|---------------------------|
| `text`    | String | Input string              |

## Return Type
- **Integer**: Number of characters in `text`.

## Logic
- `TextCountCharacter = Len(text)`

## Example
```
=TextCountCharacter("Hello")  → 5
=TextCountCharacter("")       → 0
=TextCountCharacter("A")      → 1
```

## Notes
- Wraps VBA `Len()`.
- Counts all characters including spaces.