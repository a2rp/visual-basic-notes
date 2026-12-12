# Chapter 008: Conversions, Parsing, and Validation

Users type text, even when they intend to enter a number or date. A program must convert that text into the type it needs and decide what to do when the text is invalid. This chapter explains safe conversions, parsing, culture-aware input, validation, and why invalid input should be handled as a normal possibility.

## Learning goals

After this chapter, you can distinguish conversion from parsing, use `TryParse`, choose a numeric type, validate ranges, provide useful feedback, and avoid crashes caused by malformed input.

## 1. Conversion versus parsing

A conversion changes a value from one type to another. If you already have a number, converting it to text is straightforward:

```vb
Dim quantity As Integer = 12
Dim quantityText As String = quantity.ToString()
```

Parsing starts with text and asks whether that text represents a value of the requested type:

```vb
Dim input As String = "12"
Dim quantity As Integer = Integer.Parse(input)
```

`Parse` throws a `FormatException` if the input is not a valid integer and can throw an overflow exception if the value is outside the type’s range. This is reasonable only when the input is already trusted or when you deliberately catch failures. For ordinary user input, `TryParse` is usually simpler and safer.

## 2. Safe numeric input with `TryParse`

`TryParse` returns `True` when conversion succeeds and puts the result in an output parameter. On failure, it returns `False` instead of throwing for ordinary malformed input:

```vb
Dim input As String = Console.ReadLine()
Dim quantity As Integer

If Integer.TryParse(input, quantity) Then
    Console.WriteLine($"You entered {quantity}.")
Else
    Console.WriteLine("Please enter a whole number.")
End If
```

In VB, the variable receiving the result is passed as an `ByRef` output parameter. Declare it before the call. Do not use its value as a valid answer unless `TryParse` returned `True`.

You can provide a loop so that the user gets another chance:

```vb
Dim quantity As Integer
Dim isValid As Boolean = False

While Not isValid
    Console.Write("Quantity (1 to 100): ")
    Dim input As String = Console.ReadLine()
    isValid = Integer.TryParse(input, quantity) AndAlso
              quantity >= 1 AndAlso quantity <= 100

    If Not isValid Then
        Console.WriteLine("Enter a whole number from 1 through 100.")
    End If
End While
```

The second and third conditions only run if parsing succeeds because `AndAlso` short-circuits. This prevents using an invalid value. Loops are covered in a later chapter; here the pattern demonstrates that validation may combine format and business rules.

## 3. Validate meaning after parsing

A value can have the correct format but still be unacceptable. `-4` is a valid integer, but a quantity cannot be negative. `0` may also be invalid if at least one item is required. Separate these checks:

1. **Presence:** did the user enter a value?
2. **Format:** can the text represent the desired type?
3. **Range:** is the number within permitted limits?
4. **Business rule:** does the value make sense in this operation?

Example:

```vb
Dim seats As Integer
Dim input As String = "0"

If Not Integer.TryParse(input, seats) Then
    Console.WriteLine("Enter a whole number.")
ElseIf seats < 1 OrElse seats > 12 Then
    Console.WriteLine("Choose between 1 and 12 seats.")
Else
    Console.WriteLine($"Reserved {seats} seats.")
End If
```

A good error tells the user how to correct the input. Avoid saying only “Invalid.” Validation belongs near the boundary where untrusted data enters, even if later code also enforces important business rules.

## 4. Converting numeric values deliberately

`CInt`, `CDec`, `CDbl`, and similar conversion functions convert values. Converting a decimal to an integer can round rather than simply remove its fractional part. For truncation, use `Math.Truncate`; for a particular rounding policy, use `Math.Round` and specify the behavior you need:

```vb
Dim amount As Decimal = 7.85D
Dim nearestWhole As Integer = CInt(amount) ' conversion follows VB rounding rules
Dim down As Decimal = Math.Truncate(amount) ' 7
Dim roundedMoney As Decimal = Math.Round(amount, 1)
```

The exact behavior around midpoint values matters in financial and scientific applications. Test the chosen rounding rule with representative values and document why it is used. Avoid implicit narrowing conversions that hide data loss; `Option Strict On` helps reveal them.

For integer division, the `\` operator returns an integer result. The `/` operator performs ordinary division and can produce a fractional result:

```vb
Dim whole As Integer = 7 \ 2 ' 3
Dim fraction As Double = 7 / 2 ' 3.5
```

Choosing the operator is part of choosing the result type.

## 5. Decimal parsing and culture

Decimal separators vary by culture. In one culture, a comma may be the decimal separator; in another, a period is. `Decimal.TryParse` without an explicit culture uses the current culture. That is appropriate for interactive text meant for the current user, but it can make file formats and API payloads ambiguous.

```vb
Imports System.Globalization

Dim price As Decimal
Dim entered As String = "12.50"
Dim success As Boolean = Decimal.TryParse(entered, price)
```

For a file format that defines invariant numeric syntax, pass `CultureInfo.InvariantCulture` and appropriate `NumberStyles`:

```vb
Imports System.Globalization

Dim price As Decimal
Dim success As Boolean = Decimal.TryParse(
    "12.50",
    NumberStyles.Number,
    CultureInfo.InvariantCulture,
    price)
```

Use the same documented culture for writing and reading machine-readable values. For user-facing formatting, use the user’s culture. Do not silently replace commas with periods; that can misinterpret valid values.

## 6. Parsing dates and enums

Date input is also culture-sensitive. Prefer `DateTime.TryParse` for flexible input or `DateTime.TryParseExact` when the required format is fixed:

```vb
Imports System.Globalization

Dim meetingDate As DateTime
Dim ok As Boolean = DateTime.TryParseExact(
    "2026-12-31",
    "yyyy-MM-dd",
    CultureInfo.InvariantCulture,
    DateTimeStyles.None,
    meetingDate)
```

An exact format avoids interpreting `03/04/2026` differently in different regions. If a date is stored for a global system, decide whether it represents a calendar date or an instant in time; those are different concepts.

Enums can be parsed too. Check the result and consider whether numeric strings should be allowed:

```vb
Dim selectedMode As AppMode
Dim ok As Boolean = [Enum].TryParse("Preview", True, selectedMode)
```

The `True` argument makes parsing case-insensitive. For user input, also call `Enum.IsDefined` if only explicitly named members should be accepted; parsing a number may otherwise produce an enum value that has no declared name.

## 7. Do not use exceptions for routine input

Exceptions are useful for exceptional failures, such as a file becoming unavailable or a network request failing. They are often not the best way to check whether a user typed `abc` instead of `123`. `TryParse` communicates that failure is expected and makes normal control flow easy to see.

```vb
Dim age As Integer
If Integer.TryParse(Console.ReadLine(), age) Then
    If age >= 0 AndAlso age <= 130 Then
        Console.WriteLine("Age accepted")
    Else
        Console.WriteLine("Age must be between 0 and 130")
    End If
Else
    Console.WriteLine("Enter age using digits")
End If
```

The application should avoid echoing or logging sensitive input. If validation fails, display a safe explanation and ask for corrected input where appropriate.

## Complete example: validated ticket count

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("How many tickets (1-6)? ")
        Dim input As String = Console.ReadLine()
        Dim ticketCount As Integer

        If Not Integer.TryParse(input, ticketCount) Then
            Console.WriteLine("Please enter a whole number.")
            Return
        End If

        If ticketCount < 1 OrElse ticketCount > 6 Then
            Console.WriteLine("Ticket count must be from 1 through 6.")
            Return
        End If

        Const TicketPrice As Decimal = 12.5D
        Dim total As Decimal = ticketCount * TicketPrice
        Console.WriteLine($"Total: {total:C}")
    End Sub
End Module
```

This example separates parsing from the range rule. `Return` exits `Main` when the input cannot be used. In a friendly production interface, you might ask again instead of exiting.

## Exercises

1. Why is `Integer.TryParse` safer than `Integer.Parse` for text typed by a user?
2. Write a check that accepts a test score from 0 through 100 inclusive.
3. What can go wrong if a program parses a decimal file using the computer’s current culture when the file uses invariant syntax?
4. Which method fits a date that must be written exactly as `yyyy-MM-dd`: `DateTime.TryParse` or `DateTime.TryParseExact`?
5. What is the difference between malformed input and an out-of-range value? Give an example of each for a quantity.

### Exercise answers

1. `TryParse` returns `False` for malformed or out-of-range text and lets the program respond normally. `Parse` throws an exception that must be handled.
2. Parse first, then check: `Integer.TryParse(text, score) AndAlso score >= 0 AndAlso score <= 100`. Keep the parsed result only when the combined condition succeeds.
3. A period or comma may be interpreted differently, causing parsing to fail or produce a different value. Use `InvariantCulture` for a format that specifies invariant syntax.
4. `DateTime.TryParseExact`, with the format string `"yyyy-MM-dd"`, invariant culture, and suitable styles.
5. Malformed: `"three"` is not an integer. Out of range: `-2` parses as an integer but is not an acceptable positive quantity.

## Challenge: safe percentage calculator

Ask for a numerator and a nonzero denominator. Reject malformed text, reject a zero denominator, compute the percentage, and print it with one decimal place. Keep validation branches clear.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("Points earned: ")
        Dim numeratorText As String = Console.ReadLine()
        Dim numerator As Decimal
        If Not Decimal.TryParse(numeratorText, numerator) Then
            Console.WriteLine("Enter a valid number of points.")
            Return
        End If

        Console.Write("Total possible points: ")
        Dim denominatorText As String = Console.ReadLine()
        Dim denominator As Decimal
        If Not Decimal.TryParse(denominatorText, denominator) OrElse denominator <= 0D Then
            Console.WriteLine("Total points must be a number greater than zero.")
            Return
        End If

        Dim percentage As Decimal = numerator / denominator * 100D
        Console.WriteLine($"Score: {percentage:F1}%")
    End Sub
End Module
```

If the domain requires the numerator to be between zero and the total, add that business validation explicitly. The example focuses on safe conversion and division.

## Key takeaways

- Parsing is a fallible operation because external text may be malformed.
- Prefer `TryParse` for routine user input and check its Boolean result before using the output value.
- Validate both format and domain rules such as ranges and nonzero denominators.
- Use explicit culture rules for machine-readable files and APIs.
- Use exact date parsing when the format is part of the contract.
- Make rounding and precision policies intentional.

## References

- [Parsing strings in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/strings/parsing-strings)
- [Numeric conversion functions](https://learn.microsoft.com/dotnet/visual-basic/language-reference/functions/type-conversion-functions)
- [Decimal.TryParse](https://learn.microsoft.com/dotnet/api/system.decimal.tryparse)
- [DateTime.TryParseExact](https://learn.microsoft.com/dotnet/api/system.datetime.tryparseexact)
