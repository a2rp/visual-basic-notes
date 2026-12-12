# Chapter 009: Console Input, Output, and String Formatting

The console is a simple text-based way for a program to communicate with a person. A console application can display instructions, read a line of text, validate it, and show a result. The same fundamentals also help when you run a program in a terminal or inspect diagnostic output.

## Learning goals

You will use `Console.Write`, `Console.WriteLine`, and `Console.ReadLine`; distinguish input from output; format numbers, dates, and strings; create predictable output; and handle end-of-input thoughtfully.

## 1. Writing output

`Console.WriteLine` writes text followed by a newline. The next output begins on a new line:

```vb
Console.WriteLine("Welcome!")
Console.WriteLine("Choose an option.")
```

`Console.Write` writes text without ending the line, which is useful for prompts:

```vb
Console.Write("Your name: ")
```

Output can include variables and expressions. Use string interpolation for readable messages:

```vb
Dim name As String = "Mina"
Dim lessons As Integer = 4
Console.WriteLine($"{name} completed {lessons} lessons.")
```

The `$` before the opening quote enables interpolation. Expressions inside `{}` are evaluated and converted to text. If the expression is more involved, calculate it first and give it a name. This makes the message easier to read and the calculation easier to test.

## 2. Reading console input

`Console.ReadLine()` reads a line and returns it as a `String` (or `Nothing` if input reaches end-of-stream). The result is text even if the user typed digits:

```vb
Console.Write("What is your name? ")
Dim name As String = Console.ReadLine()
Console.WriteLine($"Hello, {name}!")
```

To work with a number, parse it. User input is untrusted, so use `TryParse` and handle failure:

```vb
Console.Write("How many books? ")
Dim text As String = Console.ReadLine()
Dim bookCount As Integer

If Integer.TryParse(text, bookCount) Then
    Console.WriteLine($"You listed {bookCount} books.")
Else
    Console.WriteLine("Please enter a whole number.")
End If
```

`ReadLine` can return `Nothing` when a redirected stream closes or the user sends end-of-input. Interactive terminal behavior varies by environment, but robust programs should not assume input is always present. You can test `If text Is Nothing Then` before parsing and respond with a clear message or exit cleanly.

## 3. Keep prompts and validation understandable

A good interaction tells people what to enter and what range is acceptable:

```vb
Console.Write("Rating from 1 to 5: ")
Dim input As String = Console.ReadLine()
Dim rating As Integer

If Not Integer.TryParse(input, rating) Then
    Console.WriteLine("Use a whole number, such as 4.")
ElseIf rating < 1 OrElse rating > 5 Then
    Console.WriteLine("Rating must be between 1 and 5.")
Else
    Console.WriteLine($"Thanks for rating us {rating}.")
End If
```

Avoid asking “Enter a value” without explaining the expected type or allowed range. Avoid printing an error and then using the invalid value anyway. A program should have a clear path for each outcome: accepted input, invalid input, and missing input.

When several prompts are used, state units: “Distance in kilometers” is clearer than “Distance.” If output contains user-supplied text, treat it as data. Do not execute it as code or assume it is safe as a file name or command.

## 4. Format values for people

A format specifier can control how an interpolated expression is displayed:

```vb
Dim price As Decimal = 1234.5D
Dim ratio As Double = 0.75678
Dim eventDate As DateTime = New DateTime(2026, 12, 31)

Console.WriteLine($"Price: {price:C}")
Console.WriteLine($"Completion: {ratio:P1}")
Console.WriteLine($"Date: {eventDate:d}")
Console.WriteLine($"Date/time: {eventDate:yyyy-MM-dd HH:mm}")
```

- `C` formats a number as currency using the current culture.
- `P1` formats a ratio as a percentage with one decimal place. A value of `0.75678` displays near `75.7%`.
- `N2` formats a number with two decimal places and grouping separators.
- Custom date/time formats can specify year, month, day, hour, and minute.

Formatting affects text only; it does not change the stored value. Currency symbol and separators can differ between cultures. For predictable machine-readable data, use a defined invariant format rather than user-facing `C` or `N` formats. For dates, be explicit about whether you need a local display, a UTC instant, or an invariant date string.

## 5. Alignment and composite formatting

Interpolation also supports alignment. A positive width aligns text to the right; a negative width aligns it to the left:

```vb
Console.WriteLine($"{"Item",-16}{"Qty",5}{"Price",12}")
Console.WriteLine($"{"Tea",-16}{3,5}{12.5D,12:C}")
```

This can create a small text table. Alignment is a minimum width, not a maximum, so long text can extend beyond the column. For more complex output, construct columns carefully or use a reporting library.

Composite formatting is an alternative:

```vb
Console.WriteLine("{0} has {1} points.", name, score)
```

Prefer interpolation for ordinary code because it keeps values near the message. Composite formatting remains useful for APIs that accept a format string and argument list.

## 6. Newlines, tabs, and special characters

Use `Environment.NewLine` when you need an explicit newline inside a string. `vbTab` inserts a tab character. Interpolated strings can contain line breaks, but separate `WriteLine` calls are often clearer for console output:

```vb
Console.WriteLine("First line")
Console.WriteLine("Second line")
```

A double quote inside a regular VB string is escaped by doubling it:

```vb
Dim quote As String = "She said, ""Hello!"""
```

VB also supports string literals that span lines in modern language versions. For portable readability, keep simple strings on one line or concatenate intentionally. For arbitrary text blocks, use a resource or file rather than maintaining a large literal in code.

## 7. Make output testable

Consistent output is easier for people and automated checks to understand. Avoid changing punctuation, labels, or units unpredictably. Separate calculation from printing where useful:

```vb
Dim subtotal As Decimal = quantity * unitPrice
Dim tax As Decimal = subtotal * taxRate
Dim total As Decimal = subtotal + tax

Console.WriteLine($"Subtotal: {subtotal:C}")
Console.WriteLine($"Tax: {tax:C}")
Console.WriteLine($"Total: {total:C}")
```

This makes the values explicit and gives a future test a clear target. Do not format a value prematurely if later calculations still need the number. Keep numeric values numeric until the output boundary.

## Complete example: tip calculator

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("Bill amount: ")
        Dim amountText As String = Console.ReadLine()
        Dim bill As Decimal

        If Not Decimal.TryParse(amountText, bill) OrElse bill < 0D Then
            Console.WriteLine("Enter a valid, nonnegative bill amount.")
            Return
        End If

        Console.Write("Tip percentage (for example, 15): ")
        Dim tipText As String = Console.ReadLine()
        Dim tipPercent As Decimal
        If Not Decimal.TryParse(tipText, tipPercent) OrElse tipPercent < 0D Then
            Console.WriteLine("Enter a valid, nonnegative percentage.")
            Return
        End If

        Dim tip As Decimal = bill * tipPercent / 100D
        Dim total As Decimal = bill + tip
        Console.WriteLine($"Tip: {tip:C}")
        Console.WriteLine($"Total: {total:C}")
    End Sub
End Module
```

This example uses the current culture for input and output. If your application accepts data in a fixed format, specify the culture explicitly, as discussed in Chapter 008.

## Exercises

1. What is the difference between `Console.Write` and `Console.WriteLine`?
2. Why does `Console.ReadLine()` return text even when a user types `42`?
3. Format a `Decimal` named `subtotal` as currency in an interpolated string.
4. A ratio variable stores `0.82`. Which format specifier can show it as `82.0%`?
5. Why should a program keep `total` as a number until it is ready to display it?

### Exercise answers

1. `Write` leaves the cursor on the same line; `WriteLine` appends a newline.
2. Console input is a sequence of characters. Parsing must determine whether those characters represent a valid number.
3. `Console.WriteLine($"Subtotal: {subtotal:C}")`.
4. `{ratio:P1}` displays a percentage with one digit after the decimal point.
5. Numeric values can still be calculated and compared. Formatting turns a value into text and should usually happen only at the display or serialization boundary.

## Challenge: mini order summary

Prompt for an item name, quantity, and unit price. Reject blank names, nonpositive quantities, and negative or malformed prices. Print an aligned receipt with subtotal and a fixed 5% discount. Include currency formatting.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("Item name: ")
        Dim itemName As String = Console.ReadLine()
        If String.IsNullOrWhiteSpace(itemName) Then
            Console.WriteLine("Item name cannot be blank.")
            Return
        End If

        Console.Write("Quantity: ")
        Dim quantity As Integer
        If Not Integer.TryParse(Console.ReadLine(), quantity) OrElse quantity <= 0 Then
            Console.WriteLine("Quantity must be a positive whole number.")
            Return
        End If

        Console.Write("Unit price: ")
        Dim unitPrice As Decimal
        If Not Decimal.TryParse(Console.ReadLine(), unitPrice) OrElse unitPrice < 0D Then
            Console.WriteLine("Price must be a valid nonnegative amount.")
            Return
        End If

        Dim subtotal As Decimal = quantity * unitPrice
        Dim discount As Decimal = subtotal * 0.05D
        Dim total As Decimal = subtotal - discount
        Console.WriteLine()
        Console.WriteLine($"{"Item",-18}{itemName}")
        Console.WriteLine($"{"Quantity",-18}{quantity}")
        Console.WriteLine($"{"Subtotal",-18}{subtotal,12:C}")
        Console.WriteLine($"{"Discount (5%)",-18}{discount,12:C}")
        Console.WriteLine($"{"Total",-18}{total,12:C}")
    End Sub
End Module
```

For a real shop, discounts may need eligibility rules and rounding at a specific stage. Here the discount is intentionally fixed for practice.

## Key takeaways

- `Write` and `WriteLine` differ by whether they end the current line.
- Console input arrives as text; validate and parse it before calculation.
- Use interpolation and format specifiers to make output readable.
- Culture affects currency, decimal separators, and date display.
- Keep values typed until the presentation boundary.
- Stable labels and formatting make programs easier to use and test.

## References

- [Console.ReadLine](https://learn.microsoft.com/dotnet/api/system.console.readline)
- [Console.WriteLine](https://learn.microsoft.com/dotnet/api/system.console.writeline)
- [Composite formatting](https://learn.microsoft.com/dotnet/standard/base-types/composite-formatting)
- [Date and time format strings](https://learn.microsoft.com/dotnet/standard/base-types/custom-date-and-time-format-strings)
