# TextExtractEmail

**Function:** `TextExtractEmail(text As String, Optional index As Variant) As Variant`

## Description
Extracts email addresses from text using the regex pattern from `GetPattern("EMAIL")`. Without index returns all emails comma-separated.

## Signature
```vba
Function TextExtractEmail(text As String, Optional index As Variant) As Variant
```

## Parameters
| Parameter   | Type          | Description                        |
|-------------|---------------|------------------------------------|
| `text`      | String        | Input text to search               |
| `index`     | Optional Variant| Index of email to extract (1-based) |

## Return Type
- **Variant**: Comma-separated list of emails, or single email at given index.

## Regex Pattern
```
[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}
```

## Example
```
=TextExtractEmail("Contact us at info@example.com")  → "info@example.com"
=TextExtractEmail("a@b.com and c@d.com")             → "a@b.com,c@d.com"
```

## Notes
- Calls `GetPattern("EMAIL")` internally.
- Delegates to `TextRegexExtract`.
- Requires Microsoft VBScript Regular Expressions Runtime 5.5.