# Chapter 016: Scope, Modules, Optional Arguments, and Recursion

As a program grows, it needs rules for where names are visible, how code is grouped, and how procedures handle different call shapes. This chapter explores local and module-level scope, modules, optional and named arguments, `ParamArray`, and recursion.

## Learning goals

You will recognize local and module scope, organize procedures into modules, choose optional parameters carefully, call procedures with named arguments, use `ParamArray`, and understand a recursive procedure’s base case.

## 1. Scope limits where a name can be used

Scope is the region of code where a variable or procedure name is available. A variable declared inside a procedure is local to that procedure:

```vb
Sub PrintMessage()
    Dim message As String = "Hello"
    Console.WriteLine(message)
End Sub
```

Code outside `PrintMessage` cannot use this local `message`. This is a useful default because a small scope limits accidental changes and makes dependencies visible.

A variable declared at module level is available to procedures in that module, subject to its accessibility:

```vb
Module Settings
    Private Const DefaultPageSize As Integer = 20

    Function GetPageSize() As Integer
        Return DefaultPageSize
    End Function
End Module
```

Module-level state can be convenient, but mutable shared state makes behavior harder to predict and test. Prefer passing a value as a parameter or storing it in an object that owns it. Constants are safer because they cannot change after compilation.

## 2. Block scope and shadowing

Variables declared inside blocks may have a narrower scope. Keep each variable close to its use so readers do not need to search far to understand it. Avoid reusing a name in a nested region to hide another variable (shadowing); even when legal, it can confuse readers about which value is being used.

```vb
Dim status As String = "pending"
If isApproved Then
    Dim approvalMessage As String = "approved"
    Console.WriteLine(approvalMessage)
End If
Console.WriteLine(status)
```

The meaningful name `approvalMessage` avoids competing with the broader `status`. Compiler scope rules can vary with declaration location and project settings, so let the compiler guide you and avoid unnecessary shadowing.

## 3. Modules organize related procedures

A `Module` groups members that can be called without creating an instance. It is useful for small console programs and simple utility functions:

```vb
Module MathHelpers
    Public Function Square(number As Integer) As Integer
        Return number * number
    End Function
End Module
```

Modules are implicitly shared/static in .NET terms. They do not represent objects with per-instance state. If each entity needs its own data and behavior, use a class instead. Keep modules cohesive: one module for unrelated network, billing, and UI operations becomes a dumping ground rather than a useful boundary.

Accessibility controls where members can be called. `Private` limits a member to its containing module or type; `Public` makes it broadly available. Use the narrowest visibility that meets the design. Details of classes and encapsulation appear in later chapters.

## 4. Optional parameters and default values

An optional parameter provides a default when the caller omits the argument:

```vb
Sub PrintGreeting(name As String, Optional greeting As String = "Hello")
    Console.WriteLine($"{greeting}, {name}!")
End Sub

PrintGreeting("Asha")
PrintGreeting("Dev", "Good morning")
```

The default should be a constant expression and should be unsurprising. Avoid using a default that must change independently across deployments. A default parameter value is compiled into callers, so changing it in a library may not change already compiled consumers until they are rebuilt. For evolving public APIs, overloads or options objects can be safer.

Optional parameters must follow required parameters. Do not create many optional switches that make every call difficult to interpret. If several values form one concept, create a named settings type instead.

## 5. Named arguments

Named arguments identify the parameter at a call site:

```vb
PrintGreeting(name:="Mina", greeting:="Welcome")
```

They can improve readability when there are multiple Boolean or numeric arguments:

```vb
CreateReport(includeArchived:=False, pageSize:=50)
```

Use the parameter names from the declaration and preserve clarity. Named arguments can also make call sites less dependent on parameter ordering, but changing public parameter names can break callers that use them by name. Treat public names as part of the API contract.

## 6. `ParamArray` for variable arguments

`ParamArray` lets a procedure accept zero or more arguments of the same element type:

```vb
Function Sum(ParamArray numbers As Integer()) As Integer
    Dim total As Integer = 0
    For Each number As Integer In numbers
        total += number
    Next
    Return total
End Function

Dim total As Integer = Sum(2, 3, 5)
```

It must be the last parameter and only one `ParamArray` can appear in a procedure. Callers can supply separate values or an array. Use this for a natural variable number of same-kind inputs, not as a substitute for a collection parameter when options or named identity matter.

## 7. Recursion and base cases

Recursion occurs when a procedure calls itself. Each call must move toward a base case that returns without another recursive call:

```vb
Function Factorial(number As Integer) As Long
    If number < 0 Then Throw New ArgumentOutOfRangeException(NameOf(number))
    If number <= 1 Then Return 1L
    Return number * Factorial(number - 1)
End Function
```

The base case is 0 or 1. For 4, the calls are `4 * 3 * 2 * 1`. Without a base case, recursion continues until a stack overflow. Validate inputs and ensure each step becomes simpler. Also be aware that recursive work can repeat calculations; an iterative loop may be clearer and more efficient for simple counting tasks.

Recursion is useful for naturally nested structures such as folders, trees, or parsing expressions. For beginner exercises, keep depth small. Production code should consider maximum depth and input validation.

## 8. Complete example: report helper

```vb
Option Strict On

Module ReportHelpers
    Public Function BuildHeading(title As String,
                                 Optional separator As Char = "="c) As String
        If String.IsNullOrWhiteSpace(title) Then
            Throw New ArgumentException("Title is required.", NameOf(title))
        End If

        Dim line As String = New String(separator, title.Length)
        Return $"{title}{Environment.NewLine}{line}"
    End Function

    Public Function JoinLabels(ParamArray labels As String()) As String
        Return String.Join(", ", labels)
    End Function
End Module

Module Program
    Sub Main()
        Console.WriteLine(ReportHelpers.BuildHeading("Monthly summary"))
        Console.WriteLine(ReportHelpers.JoinLabels("sales", "tax", "total"))
    End Sub
End Module
```

The helper module contains related formatting operations. The optional separator is easy to understand, and `ParamArray` handles a variable number of labels. The module has no hidden mutable state.

## Exercises

1. What is the scope of a variable declared inside `Sub Main`?
2. Why can mutable module-level variables make testing difficult?
3. Write a procedure with a required `name` parameter and an optional `greeting` defaulting to `"Hi"`.
4. What benefit does a named argument provide when calling a method with several Boolean values?
5. What two pieces must every safe recursive procedure consider?
6. When is `ParamArray` appropriate?

### Exercise answers

1. It is local to `Main` and its applicable nested blocks; other procedures cannot use it directly.
2. Any procedure may change shared state, so tests can depend on execution order and become harder to isolate.
3. `Sub SayHello(name As String, Optional greeting As String = "Hi")`, write the message, and close with `End Sub`.
4. The call communicates what each Boolean means rather than relying on position, such as `Save(includeHistory:=True, overwrite:=False)`.
5. A base case and a recursive step that makes progress toward that base case; also validate inputs and consider maximum depth.
6. When callers naturally provide a variable number of same-typed values to one operation.

## Challenge: recursive countdown total

Write a recursive function that returns the sum of integers from zero through `n`. Reject negative `n`. Then compare its output with an iterative sum for a small value.

### Sample solution

```vb
Option Strict On

Module Program
    Function SumTo(n As Integer) As Long
        If n < 0 Then Throw New ArgumentOutOfRangeException(NameOf(n))
        If n = 0 Then Return 0L
        Return n + SumTo(n - 1)
    End Function

    Sub Main()
        Console.WriteLine(SumTo(5)) ' 15
    End Sub
End Module
```

The call sequence is `5 + 4 + 3 + 2 + 1 + 0`. For large `n`, use an iterative solution or a closed-form formula to avoid deep recursion and possible stack exhaustion.

## Key takeaways

- Scope controls where a name can be used; narrow local scope reduces accidental coupling.
- Modules group shared procedures but are not substitutes for objects with per-instance state.
- Optional parameters need stable, clear defaults; named arguments clarify calls.
- `ParamArray` handles a variable number of same-typed arguments.
- Recursion needs a base case and progress; consider depth and use iteration when simpler.

## References

- [Scope in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/declared-elements/scope)
- [Modules](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/modules/)
- [Optional parameters](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/optional-parameters)
- [Parameter arrays](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/parameter-arrays)
