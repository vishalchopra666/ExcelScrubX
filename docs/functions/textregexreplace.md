# TextRegexReplace

**Function:** `TextRegexReplace(text As String, pattern As String, replacement As String, Optional index As Variant) As Variant`

## Description
Uses VBScript regular expressions to replace text. Creates a new `RegExp` object with specified pattern, global/ignore case options, and optionally replaces at specific index.

## Signature
```vba
Function TextRegexReplace(text As String, pattern As String, replacement As String, Optional index As Variant) As Variant
```

## Parameters
| Parameter   | Type          | Description                        |
|-------------|---------------|------------------------------------|
| `text`      | String        | Input string                       |
| `pattern`   | String        | Regex pattern                      |
| `replacement`| String    | Replacement string                 |
| `index`     | Optional Variant| Index of occurrence to replace (1-based) |

## Return Type
- **Variant**: The modified string after replacement.

## Logic
1. Create `CreateObject("VBScript.RegExp")`.
2. Set `.Pattern = pattern`, `.Global = True`, `.IgnoreCase = True`.
3. If `index` is provided:
   - Check if matches.Count > index.
   - Get start position: `matches(index).FirstIndex + 1`.
   - Replace: `Left(text, startPos - 1) & replacement & Mid(text, startPos + Len(matches(index).Value))`.
4. Else: use `regExObj.Replace(text, replacement)` for all matches.

## Example
```
=TextRegexReplace("abc123def", "[0-9]+", "X") → "abcXdef"
=TextRegexReplace("hello world", "l", "L")         → "heLLo worLd"
=TextRegexReplace("test", "t", "T", 1)             → "Test" (first match only)
```

## Notes
- Requires Microsoft VBScript Regular Expressions Runtime 5.5 enabled.
- Case-insensitive matching via `.IgnoreCase = True`.
- Returns error value (`CVErr(xlErrValue)`) if no match found and index not provided.