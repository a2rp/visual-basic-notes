# Chapter 017: Error Handling, Exceptions, and Validation

Programs encounter invalid input, missing files, network failures, and programming mistakes. Error handling helps an application respond safely and preserve useful information. It does not mean hiding every problem. Validate expected input early, use exceptions for exceptional failures, and handle an exception only where the program can take a meaningful action.

## Learning goals

You will distinguish validation from exception handling, use `Try...Catch...Finally`, throw appropriate exceptions, clean up resources, avoid swallowing errors, and provide helpful but safe messages.

## 1. Expected invalid data versus exceptional failure

If a person types `abc` when asked for an integer, that is an expected input possibility. Use `TryParse` and show a correction message. Do not use exceptions as the routine way to check ordinary user input:

```vb
Dim age As Integer
If Not Integer.TryParse(Console.ReadLine(), age) Then
    Console.WriteLine("Enter a whole number for age.")
    Return
End If
```

An exception signals an operation that could not continue normally, such as opening a file that is missing or parsing a required configuration file that is corrupt. Exceptions carry a type and message, and they can propagate up the call stack until handled. Catch them at a boundary where you can recover, retry, report, or safely stop.

## 2. `Try...Catch...Finally`

The `Try` block contains an operation that may fail. `Catch` handles selected exception types. `Finally` runs whether the operation succeeds or throws, so it is useful for cleanup that must happen in either case:

```vb
Try
    Dim text As String = IO.File.ReadAllText("settings.json")
    Console.WriteLine(text)
Catch ex As IO.FileNotFoundException
    Console.WriteLine("Settings file was not found.")
Catch ex As IO.IOException
    Console.WriteLine("The settings file could not be read.")
Finally
    Console.WriteLine("Read attempt finished.")
End Try
```

Catch the most specific expected exceptions first. A broader base exception would otherwise catch more specific types before their handlers can run. Do not catch `Exception` merely to print “failed” and continue as if the operation succeeded.

## 3. Let errors propagate when you cannot handle them

A procedure should not catch an exception unless it can do something useful. If a lower-level method cannot recover, it can allow the exception to propagate. At a top-level boundary, an application can log details, show a safe message, and stop or offer a retry.

Avoid empty catch blocks:

```vb
' Bad: hides failure and gives callers no clue.
Try
    SaveFile()
Catch
End Try
```

If you add context and rethrow, use `Throw` by itself inside a catch to preserve the original stack trace. `Throw ex` resets relevant stack information and makes diagnosis harder. If you wrap an exception in another exception, include the original as the inner exception:

```vb
Catch ex As IO.IOException
    Throw New InvalidOperationException("Could not save the report.", ex)
End Try
```

Only wrap when the new context is useful to the caller. Never expose sensitive file paths, tokens, or raw exception details to untrusted users.

## 4. Throw exceptions for violated contracts

A method can reject invalid arguments at its boundary:

```vb
Function CalculateArea(width As Decimal, height As Decimal) As Decimal
    If width < 0D Then Throw New ArgumentOutOfRangeException(NameOf(width))
    If height < 0D Then Throw New ArgumentOutOfRangeException(NameOf(height))
    Return width * height
End Function
```

Use exception types that explain the problem: `ArgumentNullException` for a required missing reference, `ArgumentException` for invalid argument content, and `ArgumentOutOfRangeException` for an invalid range. `NameOf` avoids repeating an identifier as a string and keeps refactoring safer.

A public method’s documentation should describe its preconditions and exceptions. Do not use exceptions to communicate routine alternatives that callers are expected to handle frequently; a `Boolean` result, nullable result, or result type may be clearer.

## 5. Cleanup and `Using`

Files, streams, and database connections use operating-system or external resources. Dispose them when finished. A `Using` block ensures disposal even if an exception occurs:

```vb
Using reader As New IO.StreamReader("notes.txt")
    Dim content As String = reader.ReadToEnd()
    Console.WriteLine(content)
End Using
```

The compiler translates `Using` into reliable cleanup behavior. Prefer it over manually calling `Close` in several branches. Objects that implement `IDisposable` should generally be disposed by the code that owns their lifetime. If an exception occurs while disposing, it can also surface; design resource boundaries thoughtfully.

## 6. Validation and error messages

Validation checks whether data satisfies format and business rules before use. Separate the steps so messages can explain what failed:

1. Is the value present?
2. Does it parse into the needed type?
3. Is it inside the allowed range?
4. Is it permitted by the business rule?

Example: a discount percent may parse as a decimal but still need to be between zero and one. Validation messages should state the expected correction, such as “Enter a percent from 0 to 100.” Avoid leaking implementation details like a database connection string.

Validate untrusted input at boundaries: user interfaces, HTTP endpoints, files, and external services. Internal methods can still assert their contracts, because callers may change later. Security-critical rules must be enforced on the trusted server side, not only in a client application.

## 7. Logging and diagnostics

When a failure needs investigation, record useful context through a logging system. Include a correlation or operation identifier where appropriate, but avoid passwords, access tokens, payment details, and other sensitive data. A user-facing message can be short while a secure log records diagnostic details with access controls.

Do not log and rethrow at every layer; that creates duplicate records. Usually log once at the boundary responsible for handling the failure. Preserve the exception object when adding context so the stack trace remains available.

## 8. Complete example: safe file read

```vb
Option Strict On

Module Program
    Function ReadNotes(path As String) As String
        If String.IsNullOrWhiteSpace(path) Then
            Throw New ArgumentException("A path is required.", NameOf(path))
        End If

        Try
            Using reader As New IO.StreamReader(path)
                Return reader.ReadToEnd()
            End Using
        Catch ex As IO.FileNotFoundException
            Console.WriteLine("The notes file does not exist.")
            Return String.Empty
        Catch ex As UnauthorizedAccessException
            Console.WriteLine("The application cannot access the notes file.")
            Return String.Empty
        End Try
    End Function

    Sub Main()
        Dim notes As String = ReadNotes("notes.txt")
        If notes.Length > 0 Then Console.WriteLine(notes)
    End Sub
End Module
```

The function handles only errors for which it has a defined fallback. A production app may instead return a result type distinguishing an empty file from a failed read. It also needs a clear path policy; do not blindly accept arbitrary user paths.

## Exercises

1. Why is `TryParse` generally preferable to catching `FormatException` for routine numeric input?
2. What should you do when a procedure catches an exception but cannot recover or add useful context?
3. What does a `Finally` block help guarantee?
4. Which exception is suitable when a required string argument is `Nothing`?
5. Why is `Using` safer than calling `Close` in only the success branch?
6. Name two kinds of information that should not be written to ordinary logs.

### Exercise answers

1. Invalid text is expected, and `TryParse` expresses that normal outcome without throwing. It is simpler and more efficient for ordinary validation.
2. Let it propagate; do not swallow it. Handle it at a boundary that can recover or communicate failure.
3. It runs cleanup code whether the `Try` block completes or an exception is thrown.
4. `ArgumentNullException` (for example, `Throw New ArgumentNullException(NameOf(value))`).
5. `Using` guarantees disposal on normal and exceptional exits, while a success-only close may leak the resource when an exception occurs.
6. Passwords/access tokens and payment or personal data are examples; follow the organization’s data-handling policy.

## Challenge: validated file summary

Create a function that takes a file path, checks that it is nonblank, reads the file safely with `Using`, and returns the number of characters. Decide what to do for a missing file and inaccessible file; provide a useful user-facing message without showing raw exception details.

### Sample solution

```vb
Option Strict On

Module Program
    Function CountCharacters(path As String) As Integer?
        If String.IsNullOrWhiteSpace(path) Then
            Throw New ArgumentException("A file path is required.", NameOf(path))
        End If

        Try
            Using reader As New IO.StreamReader(path)
                Return reader.ReadToEnd().Length
            End Using
        Catch ex As IO.FileNotFoundException
            Console.WriteLine("File not found. Check the path and try again.")
            Return Nothing
        Catch ex As UnauthorizedAccessException
            Console.WriteLine("You do not have permission to read this file.")
            Return Nothing
        Catch ex As IO.IOException
            Console.WriteLine("The file could not be read.")
            Return Nothing
        End Try
    End Function

    Sub Main()
        Dim count As Integer? = CountCharacters("notes.txt")
        If count.HasValue Then Console.WriteLine($"Characters: {count.Value}")
    End Sub
End Module
```

An empty file returns zero, while a failed read returns `Nothing`, so the caller can distinguish the outcomes. A production API may model success and error information more explicitly.

## Key takeaways

- Validate routine user input with explicit checks such as `TryParse`.
- Use exceptions for failures that prevent normal completion, and catch only where recovery is possible.
- Catch specific exception types before broader ones; do not swallow failures.
- Use `Using` for disposable resources such as readers and streams.
- Give callers useful safe messages, and keep secrets out of logs and error text.

## References

- [Exception handling statements](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/try-catch-finally-statement)
- [Exception handling best practices](https://learn.microsoft.com/dotnet/standard/exceptions/best-practices-for-exceptions)
- [Using statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/using-statement)
- [Throw statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/throw-statement)
