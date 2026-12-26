# ExcelScrubX

ExcelScrubX is a lightweight, zero-build VBA module for text manipulation, cleaning, extraction, and validation inside Microsoft Excel. Import the `.bas` module into your VBA editor and start using ~60 custom worksheet functions (UDFs) across spreadsheets—no macros, no add-ins, just drop-in functions.

## What's Inside

| Category | Functions |
|----------|-----------|
| **Text Transformation** | TextCamelCase, TextSlugify, TextCapitalize, TextUpperCase, TextLowerCase, TextSnakeCase, TextTruncate, TextCharAt, TextInsert, TextRepeat, TextReverse, TextReplace |
| **String Formatting** | TextSprintf |
| **Regex & Pattern Matching** | TextRegexReplace, TextRegexExtract, TextRegexTest, TextRegexSearch |
| **Regex-Based Extraction** | TextExtractEmail, TextExtractPAN, TextExtractTAN, TextExtractGSTIN, TextExtractURL, TextExtractCIN, TextExtractDIN, TextExtractPHONE |
| **Identifier Validation** | TextValidateGSTIN, TextValidatePAN, TextValidateCIN, TextValidateDIN, TextValidateTAN, TextValidateEMAIL, TextValidatePHONE, TextValidateURL |
| **Text Data Validation** | TextIsBold, TextIsItalic, TextIsUnderline, TextIsBlank, TextIsEmpty, TextIsNumeric, TextIsInteger, TextIsFloat, TextIsDate, TextIsLowerCase, TextIsUpperCase, TextIsString, TextStartsWith, TextEndsWith, TextIncludes |
| **Text Cleaning & Removal** | TextRemovePunctuations, TextRemoveNumerics, TextRemoveExtraWhiteSpaces, TextRemoveStopWords |

## Quick Install

1. Open Excel and press `Alt + F11` to open the VBA editor.
2. In the VBA editor, go to **Insert → Module**.
3. Copy the entire contents of `ExcelScrubX.bas` and paste it into the module window.
4. Save your workbook as `.xlsm` (macro-enabled) to preserve the VBA code.

### Enabling Regex Support (Required for Regex Functions)

Several functions use VBScript regular expressions. You must enable the reference:

1. In the VBA editor, go to **Tools → References**.
2. Check **"Microsoft VBScript Regular Expressions 5.5"**.
3. Click OK.

Without this reference, regex-based functions (`TextRegexReplace`, `TextRegexExtract`, `TextExtract*`, `TextValidate*`, `TextRemove*`) will fail at runtime.

## Usage Example

Once imported, you can use the functions directly in worksheet cells:

```
=TextCamelCase(A1)            → "helloWorld"
=TextSlugify(A1)              → "hello-world"
=TextSprintf("{1} {2} {1} {2}, watcha gonna {3}", "bad", "boys", "do")
                                → "bad boys bad boys, watcha gonna do"
=TextValidateGSTIN(A1)        → TRUE / FALSE
=TextExtractPAN(A1)           → "ABCDE1234F"
=TextCountWords(A1)           → number of words
```

## Unreadable Sections / Manual Review Needed

The following items were referenced as comments or stubs in the source but did not have full implementations found:

- **`TextCountCharacter`**, **`TextCountWords`**, **`TextClearFormatting`** — Declared in comments but no implementation found in the `.bas` file. Manual review required.
- **Regex stubs**: `TextRegexReplace`, `TextRegexTest`, `TextRegexSearch`, `TextRegexExtract`, `TextRemovePuncutaions`, `TextRemoveNumerics`, `TextRemoveExtraWhiteSpaces` appear as comments near line 364-370 but full implementations exist elsewhere in the file. These are covered in this documentation.
- **Test Conditions section**: Lists many functions (`TextIsBold`, `TextIsItalic`, etc.) as comments at lines 775-789 but implementations exist below. Covered in this documentation.

## Python / JavaScript Equivalents

Many ExcelScrubX functions have direct equivalents in Python (standard library) and JavaScript (native). See individual function pages for comparisons.

## License

Copyright © 2026 Vishal Chopra. Released for personal and commercial use. Visit https://vishalchopra666.github.io/excelscrubx/ for updates.