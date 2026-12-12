# Chapter 014: Strings, Text Processing, and Interpolation

Text appears in names, messages, file contents, and user input. A `String` is a sequence of characters, but strings are immutable: an operation creates a new string rather than changing the existing one. This chapter covers safe, readable ways to build, compare, search, and format text.

## Learning goals

You will create strings, use interpolation, trim and search text, split and join values, compare strings intentionally, handle Unicode carefully, and decide when `StringBuilder` is useful.

## 1. Create and combine strings

Use double quotes for string literals. Double a quote inside a VB string to include it:

```vb
Dim title As String = "Visual Basic Notes"
Dim quote As String = "She said, ""Welcome!"""
```

Use `&` to concatenate strings. It makes text joining clear:

```vb
Dim firstName As String = "Maya"
Dim lastName As String = "Rao"
Dim fullName As String = firstName & " " & lastName
```

For a message containing variables or expressions, interpolation is often easier to read:

```vb
Dim lessons As Integer = 8
Dim message As String = $"{fullName} completed {lessons} lessons."
```

Place expressions in braces. Use a format specifier after a colon when needed, such as `{price:C}` or `{ratio:P0}`. For complex calculations, calculate into a named variable first rather than placing a long expression in the message.

## 2. Strings are immutable

An immutable value cannot be changed in place. Methods such as `Replace`, `Trim`, and `ToUpperInvariant` return a new string:

```vb
Dim label As String = "  tea  "
Dim cleaned As String = label.Trim()
Console.WriteLine(label.Length)   ' still includes the spaces
Console.WriteLine(cleaned.Length)
```

If you ignore the returned value, the original stays the same. This is a common source of confusion. Strings are immutable by design, which allows them to be shared safely and simplifies reasoning about them.

Repeated concatenation in a small loop is usually fine. When building a very large string in a loop, use `System.Text.StringBuilder` to avoid repeatedly allocating intermediate strings:

```vb
Imports System.Text

Dim builder As New StringBuilder()
For number As Integer = 1 To 3
    builder.AppendLine($"Item {number}")
Next
Dim report As String = builder.ToString()
```

Do not use `StringBuilder` automatically for every interpolation; a few joins are clearer with `&` or `$"..."`.

## 3. Clean and normalize input

`Trim` removes whitespace at both ends; `TrimStart` and `TrimEnd` remove it at one side. `String.IsNullOrWhiteSpace` checks for `Nothing`, an empty string, or only whitespace:

```vb
If String.IsNullOrWhiteSpace(userName) Then
    Console.WriteLine("Name is required.")
End If
```

Use `ToUpperInvariant` or `ToLowerInvariant` for culture-independent normalization of identifiers whose rules are explicitly case-insensitive. For natural language, case rules can vary by culture. Avoid modifying text for comparison when a comparison method can express the intended behavior.

Normalization is not the same as validation. A trimmed email address still needs a defined validation policy; a lowercased identifier may have security implications if the system considers case significant. Preserve the original value when presentation or auditing requires it.

## 4. Search, replace, and extract

`Contains`, `StartsWith`, and `EndsWith` answer common search questions. Choose a `StringComparison` so behavior is explicit:

```vb
Dim fileName As String = "REPORT.CSV"
Dim isCsv As Boolean = fileName.EndsWith(
    ".csv", StringComparison.OrdinalIgnoreCase)
```

For machine identifiers, protocol tokens, and file extensions, ordinal comparison is often the right choice. For language-aware user text, a culture-aware comparison may be appropriate. Avoid assuming that all cultures order and compare letters identically.

`IndexOf` returns a zero-based position or -1 when no match exists. `Substring` extracts text by position and length, but invalid ranges throw exceptions. Prefer higher-level operations where possible and validate the index first.

```vb
Dim text As String = "chapter-014.md"
Dim dotPosition As Integer = text.LastIndexOf("."c)
If dotPosition >= 0 Then
    Console.WriteLine(text.Substring(dotPosition + 1))
End If
```

`Replace` creates a new string:

```vb
Dim cleanedPath As String = userPath.Replace("\", "/")
```

For actual file paths, use `System.IO.Path` APIs rather than manually replacing separators.

## 5. Split and join text

Use `Split` to divide text into pieces and `String.Join` to combine items with a separator:

```vb
Dim tags As String() = "vb, dotnet, beginner".Split(","c)
For Each tag As String In tags
    Console.WriteLine(tag.Trim())
Next

Dim listText As String = String.Join(" | ", tags)
```

`Split` may return empty entries for repeated or trailing separators. Decide how those should be handled. Do not parse a structured format such as CSV by splitting on commas; fields may contain quoted commas, escapes, or newlines. Use a proper CSV parser for CSV data.

## 6. Compare strings intentionally

The `=` operator can compare string contents, but comparison rules and culture can affect sorting and matching. For predictable comparisons, use `String.Equals` with a `StringComparison` value:

```vb
Dim sameCommand As Boolean = String.Equals(
    input, "quit", StringComparison.OrdinalIgnoreCase)
```

Use `Ordinal` for exact, culture-independent matching. Use `OrdinalIgnoreCase` for identifiers where case should be ignored. Use culture-aware comparison for text that should follow linguistic rules, such as sorting a list of names for a user. Never use culture-sensitive matching for security tokens or protocol commands.

When sorting, distinguish equality from ordering. A case-insensitive equality test answers whether two identifiers match under a rule; a sorting comparison determines which one comes first. Pick the rule once and apply it consistently throughout a feature. For database lookups, follow the database’s documented collation so application-side checks do not disagree with stored comparisons.

## 7. Unicode and character counting

The `String.Length` property counts UTF-16 code units, not necessarily the number of visible characters. Some symbols use more than one code unit, and a visible glyph may combine multiple Unicode code points. For basic beginner programs, `Length` is adequate for simple checks; applications that enforce user-perceived character limits should use text-element-aware APIs.

Do not assume one `Char` always represents one complete visible character. International text can contain accents, combining marks, emoji, and writing systems that require multiple code points. Preserve Unicode text and use well-supported libraries for advanced text processing.

## 8. Complete example: normalize a menu command

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("Command (help, about, quit): ")
        Dim input As String = Console.ReadLine()
        Dim command As String = If(input, String.Empty).Trim()

        If String.Equals(command, "help", StringComparison.OrdinalIgnoreCase) Then
            Console.WriteLine("Enter a command shown in the menu.")
        ElseIf String.Equals(command, "about", StringComparison.OrdinalIgnoreCase) Then
            Console.WriteLine("This is a small VB.NET demo.")
        ElseIf String.Equals(command, "quit", StringComparison.OrdinalIgnoreCase) Then
            Console.WriteLine("Goodbye.")
        Else
            Console.WriteLine($"Unknown command: {command}")
        End If
    End Sub
End Module
```

This trims accidental spaces and uses an ordinal case-insensitive comparison. If input ends unexpectedly, `If(input, String.Empty)` supplies a safe fallback.

## Exercises

1. Why does `text.Trim()` not change `text` unless you assign the result?
2. Write an interpolated string that prints a product name and its price as currency.
3. What value does `IndexOf` return when it cannot find the search text?
4. Which comparison should you use for a case-insensitive command such as `exit`?
5. Why is splitting CSV text at every comma unsafe?
6. Does `String.Length` always count visible characters? Explain briefly.

### Exercise answers

1. Strings are immutable. `Trim` returns a new string; it does not edit the original object.
2. For example: `$"{productName}: {price:C}"`.
3. It returns -1; test for a nonnegative position before using it.
4. `String.Equals(input, "exit", StringComparison.OrdinalIgnoreCase)`.
5. A quoted CSV field may contain a comma, so a basic split can break one field into several incorrect pieces. Use a CSV parser.
6. No. Length counts UTF-16 code units; a displayed symbol may consist of multiple units or Unicode elements.

## Challenge: simple tag cleaner

Given a comma-separated tag line, split it, trim each tag, ignore empty tags, and print the remaining tags joined by ` | `. Preserve the original casing.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Dim input As String = "  Visual Basic, dotnet, , beginner  "
        Dim pieces As String() = input.Split(","c)
        Dim cleaned As New List(Of String)()

        For Each piece As String In pieces
            Dim tag As String = piece.Trim()
            If tag.Length > 0 Then cleaned.Add(tag)
        Next

        Console.WriteLine(String.Join(" | ", cleaned))
    End Sub
End Module
```

This example uses `List(Of String)`, introduced in the collections chapter. Add `Imports System.Collections.Generic` if the project does not provide that namespace through implicit imports.

## Key takeaways

- Strings are immutable; text operations return new strings.
- Use interpolation for readable messages and `StringBuilder` for large repeated construction.
- Trim and validate user input, but do not mistake normalization for validation.
- Select comparison rules explicitly, especially for identifiers and security-sensitive values.
- `Split` is for simple delimiters; structured formats need a format-aware parser.
- `Length` counts UTF-16 code units, not necessarily visible characters.

## References

- [Strings in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/strings/)
- [String class](https://learn.microsoft.com/dotnet/api/system.string)
- [String comparison best practices](https://learn.microsoft.com/dotnet/standard/base-types/best-practices-strings)
- [StringBuilder](https://learn.microsoft.com/dotnet/api/system.text.stringbuilder)
