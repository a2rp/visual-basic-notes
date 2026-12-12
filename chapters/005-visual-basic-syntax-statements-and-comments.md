# Chapter 005: Visual Basic Syntax, Statements, and Comments

Visual Basic code is made of statements that describe actions. The compiler checks that those statements follow the language rules, then translates them into a form the .NET runtime can execute. This chapter introduces the shape of a VB.NET program, statement endings, identifiers, comments, indentation, and a few compiler-friendly habits that make code easier to read.

## Learning goals

By the end, you can read a small console program, recognize statements and blocks, use comments and line continuation, understand case-insensitive names, and diagnose common syntax mistakes.

## 1. The shape of a program

A program starts at an entry point. In a modern SDK-style console project, `Program.vb` may contain top-level statements:

```vb
Option Strict On

Console.WriteLine("Hello, learner!")
```

In this short form, the compiler supplies the surrounding program structure. Many tutorials and larger applications instead show an explicit `Module` and `Sub Main`:

```vb
Option Strict On

Module Program
    Sub Main()
        Console.WriteLine("Hello, learner!")
    End Sub
End Module
```

`Module Program` begins a module block, `Sub Main()` begins a procedure, and each matching `End` closes its block. The indented line is a statement inside `Main`. The entry point is where execution begins. A project normally uses one startup entry point; if you add another, configure the project deliberately rather than leaving the compiler uncertain.

VB.NET is generally case-insensitive for keywords and identifiers. `Console`, `console`, and `CONSOLE` refer to the same name in contexts where the identifier is valid. Still, follow conventional casing: `Console.WriteLine`, `Main`, and `studentName` are easier for other people to scan.

## 2. Statements and line endings

Most statements occupy one physical line. Unlike languages that require a semicolon after every statement, VB normally ends a statement at the line break:

```vb
Dim firstName As String = "Mira"
Dim score As Integer = 92
Console.WriteLine(firstName & " scored " & score)
```

A colon can put multiple statements on one line:

```vb
Dim x As Integer = 2 : Dim y As Integer = 3
```

This is legal but usually hurts readability. Prefer one statement per line so that errors and changes are easier to locate.

A statement that is too long can be split across lines. Modern VB often permits implicit line continuation after an operator or inside parentheses:

```vb
Dim total As Decimal = price * quantity +
                       shipping

Dim message As String = String.Format(
    "{0} items cost {1:C}", quantity, total)
```

If a position does not allow implicit continuation, the explicit continuation character is a space followed by underscore (` _`):

```vb
Dim fullName As String = firstName & " " & _
                         lastName
```

The underscore must be the last non-whitespace character on that physical line. Use continuation to group one expression, not to turn a complicated expression into an unreadable wall of code. Parentheses can clarify the grouping and often allow implicit continuation.

## 3. Blocks, indentation, and keywords

Many VB constructs have a clear opening and closing pair. For example, `If` and `End If`, `For` and `Next`, and `Try` and `End Try` form blocks. Indentation does not change the language meaning, but it reveals the block structure to readers:

```vb
If score >= 60 Then
    Console.WriteLine("Pass")
Else
    Console.WriteLine("Try again")
End If
```

A missing `End If` or an extra `Next` is a syntax error. A mismatched block can also make the compiler report an error on a later line, so inspect the nearest opening construct when the reported location seems surprising.

Use `Then` with a multiline `If`. A single-line conditional can be written like this:

```vb
If isReady Then Console.WriteLine("Starting")
```

For beginners, multiline form is clearer, especially when the body grows or an `Else` is needed. A one-line `If` expression is different from the `If` statement:

```vb
Dim label As String = If(score >= 60, "Pass", "Retry")
```

This returns one of two values. The statement form performs actions in branches. Pick the form that communicates your intent.

## 4. Comments and documentation

A comment begins with an apostrophe. The compiler ignores text from the apostrophe through the end of that line:

```vb
' Store the number of attempts allowed.
Dim maxAttempts As Integer = 3

Dim remaining As Integer = maxAttempts ' updated after each guess
```

Use comments to explain a reason, an assumption, or a non-obvious decision. Avoid repeating what the code already says:

```vb
' Weak: Add one to count.
count += 1

' Better: The first row is a header, so start numbering data rows at one.
Dim firstDataRow As Integer = 1
```

XML documentation comments start with `'''` immediately above a public type or member. An IDE can show the summary to callers and may include it in generated documentation:

```vb
''' <summary>Converts a temperature from Celsius to Fahrenheit.</summary>
''' <param name="celsius">Temperature in degrees Celsius.</param>
''' <returns>The equivalent Fahrenheit temperature.</returns>
Public Function ToFahrenheit(celsius As Double) As Double
    Return celsius * 9.0 / 5.0 + 32.0
End Function
```

Use XML documentation for reusable public APIs, not for every local variable. Keep it accurate when behavior changes.

## 5. Identifiers and keywords in context

An identifier is a name you choose for a variable, procedure, type, or other program element. A name should communicate meaning:

```vb
Dim itemCount As Integer = 4
Dim isMember As Boolean = True
```

Identifiers can contain letters, digits, and underscores, but they cannot begin with a digit. Spaces are not allowed. VB keywords such as `Class` and `If` already have language meanings, so avoid them as names. If you must use a keyword as an identifier, VB allows bracket escaping, for example `[Class]`, but choosing another name is almost always clearer.

VB is case-insensitive, so `itemCount` and `ItemCount` are the same identifier. Avoid declaring names that differ only by capitalization. Distinct names such as `itemCount` and `itemCost` are safer. Naming convention is a team choice; common VB style uses PascalCase for public types and members and camelCase for local variables and parameters.

## 6. Compiler errors and warnings

A syntax error means the compiler cannot interpret the code as written. Common examples include a missing quote, missing `End If`, misspelled keyword, or invalid operator. A warning usually means the program may still build, but the compiler noticed a possible issue such as an unused variable or conversion that could lose data.

Read the first relevant diagnostic, not only the final summary. Check the line named by the compiler and the line immediately before it. For example, an unterminated string may make the next line appear to be the problem. Fix one error, build again, and repeat; one root mistake can trigger several follow-on messages.

Use `Option Strict On` in learning projects. It rejects many risky implicit conversions at compile time and encourages explicit, understandable types. It does not prevent every logic error, but it helps catch an important class of mistakes early.

## 7. Complete example: a tidy greeting

```vb
Option Strict On

Module Program
    Sub Main()
        Dim firstName As String = "Asha"
        Dim city As String = "Pune"

        Console.WriteLine($"Hello, {firstName}!")
        Console.WriteLine($"You are learning VB.NET in {city}.")
    End Sub
End Module
```

Notice that each statement has one purpose, identifiers are descriptive, and indentation mirrors the module and procedure blocks. The `$"..."` form is an interpolated string: expressions inside braces are inserted into the text. String interpolation is explored more fully in the strings chapter.

## Exercises

Try each before reading its answer.

1. In the greeting example, identify the module, procedure, variables, and output statements.
2. Write a two-line program that stores your favorite subject and prints a sentence about it.
3. Fix the missing block terminator: `If isOpen Then` followed by `Console.WriteLine("Open")` and `Else` followed by `Console.WriteLine("Closed")`.
4. Which identifier is clearer for a number of books: `n`, `bookCount`, or `books`? Explain briefly.
5. Add one useful comment to a program that uses `firstDataRow = 1`. Avoid merely repeating the assignment.

### Exercise answers

1. `Program` is the module; `Main` is the procedure; `firstName` and `city` are local variables; both `Console.WriteLine` calls are output statements.
2. One answer is `Dim favoriteSubject As String = "Science"` followed by `Console.WriteLine($"I enjoy {favoriteSubject}.")`. Place both statements inside `Main` in an explicit module, or use top-level statements.
3. Add `End If` after the second `Console.WriteLine`:

   ```vb
   If isOpen Then
       Console.WriteLine("Open")
   Else
       Console.WriteLine("Closed")
   End If
   ```
4. `bookCount` is the clearest because it says the value is a count and what is being counted. `books` might instead mean a collection of books.
5. Example: `' Row zero contains column headings, so data starts at index one.` The comment explains the reason.

## Challenge: event invitation

Write a console program with a person's name, event name, and start time stored in variables. Print a three-line invitation. Include a comment explaining one non-obvious choice. Keep statements on separate lines and indent the code consistently.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Dim guestName As String = "Ravi"
        Dim eventName As String = "Community coding night"
        Dim startTime As String = "6:30 PM"

        ' Keep the time as text because this example only displays it.
        Console.WriteLine("You are invited!")
        Console.WriteLine($"Hello, {guestName}.")
        Console.WriteLine($"Join us for {eventName} at {startTime}.")
    End Sub
End Module
```

For a real scheduling application, use a date/time type instead of arbitrary time text. Here, `String` keeps the focus on syntax and output.

## Key takeaways

- A VB program contains statements; the line break usually ends each statement.
- Blocks have explicit closing keywords such as `End Sub` and `End If`.
- Indentation and one statement per line make code easier to inspect.
- Apostrophe comments explain context; XML comments document public APIs.
- Identifiers are case-insensitive in VB, so choose distinct, meaningful names.
- Fix compiler errors from the earliest useful diagnostic and rebuild.

## References

- [Visual Basic language reference](https://learn.microsoft.com/dotnet/visual-basic/language-reference/)
- [Visual Basic coding conventions](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/program-structure/coding-conventions)
- [Statements in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/)
