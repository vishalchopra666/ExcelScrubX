# TextSprintf

**Function:** `TextSprintf(formatString As String, ParamArray args() As Variant) As String`

## Description
Formats a string using placeholders like `{1}`, `{2}`, etc., which are replaced with corresponding arguments.

## Signature
```vba
Function TextSprintf(formatString As String, ParamArray args() As Variant) As String
```

## Parameters
| Parameter  | Type          | Description                        |
|------------|---------------|--------------------------------------|
| `formatString` | String    | Format string with placeholders      |
| `args`     | ParamArray  | Arguments to replace placeholders    |

## Return Type
- **String**: The formatted string with placeholders replaced.

## Logic
1. Loop through `args` (indexed from LBound to UBound).
2. For each argument `i`, replace `{i+1}` in `formatString` with `args(i)`.
3. Return final `result`.

## Example
```
=TextSprintf("{1} {2} {1} {2}, watcha gonna {3}", "bad", "boys", "do")
  → "bad boys bad boys, watcha gonna do"
```

## Notes
- Placeholders are `{1}`, `{2}`, etc. (1-based).
- Arguments are 0-based in the loop.
- If `args` is empty → returns `formatString` unchanged.
- No error handling for invalid placeholders.