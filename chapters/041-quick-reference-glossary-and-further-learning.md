# Chapter 041: Quick Reference, Glossary, and Further Learning

This final chapter is a practical index for the ideas in the course. It is not a replacement for the earlier explanations. Use it to remember the shape of common Visual Basic .NET code, look up unfamiliar terms, and choose a sensible next project. The examples use current Visual Basic syntax and ordinary .NET types; check the target framework and package documentation when an API behaves differently in your project.

## A small program to keep in mind

An application receives input, validates it, performs work, and presents a result. Keep those steps separate. For example, a console program should parse input before doing arithmetic:

```vb
Module Program
    Sub Main()
        Console.Write("Quantity: ")
        Dim text As String = Console.ReadLine()
        Dim quantity As Integer

        If Integer.TryParse(text, quantity) AndAlso quantity >= 0 Then
            Console.WriteLine($"Accepted: {quantity}")
        Else
            Console.WriteLine("Enter a whole number greater than or equal to zero.")
        End If
    End Sub
End Module
```

`TryParse` keeps ordinary invalid input from becoming an exception. The `AndAlso` operator stops evaluating once the left side is false, which is useful when the next condition depends on the first one.

## Syntax quick reference

### Variables, constants, and types

Prefer a clear type and a meaningful name. `Option Strict On` helps catch unsafe implicit conversions at compile time.

```vb
Option Strict On

Dim studentName As String = "Mina"
Dim score As Integer = 92
Dim price As Decimal = 19.95D
Dim isPublished As Boolean = False
Const MaximumAttempts As Integer = 3
```

Use `Integer` for ordinary whole-number counts, `Decimal` for money-like decimal arithmetic, `Double` for many scientific calculations, and `DateTime` for a date and time. `String` is immutable: operations such as concatenation create a new string. A nullable value type such as `Integer?` can represent either an integer or no value; check `HasValue` or use a suitable fallback before reading its value.

### Conditions and loops

```vb
If score >= 90 Then
    Console.WriteLine("A")
ElseIf score >= 80 Then
    Console.WriteLine("B")
Else
    Console.WriteLine("Keep practicing")
End If

For number As Integer = 1 To 3
    Console.WriteLine(number)
Next

For Each name As String In {"Ari", "Bo"}
    Console.WriteLine(name)
Next
```

Use `If` when a decision has a small number of clear branches. Use `Select Case` when one value is compared with several alternatives. Use `For` when you know the iteration count, `For Each` to visit every item, and `While` when repetition depends on a condition. Make sure a `While` loop changes state so it can finish.

### Procedures and functions

A `Sub` performs an action and has no return value. A `Function` returns a value. Parameters should describe the data a procedure needs.

```vb
Private Function CalculateTotal(unitPrice As Decimal,
                                quantity As Integer) As Decimal
    If quantity < 0 Then
        Throw New ArgumentOutOfRangeException(NameOf(quantity))
    End If

    Return unitPrice * quantity
End Function
```

`ByVal` passes a value to a parameter, while `ByRef` allows a procedure to replace the caller's variable. Prefer return values over `ByRef` for most beginner code because the result is easier to see at the call site. Give a procedure one clear job and use `Private` or `Public` to express its intended visibility.

### Classes and objects

A class describes a kind of object. A constructor establishes valid starting state; properties expose data with controlled access; methods implement behavior.

```vb
Public Class Book
    Public Property Title As String
    Public Property PageCount As Integer

    Public Sub New(title As String, pageCount As Integer)
        If String.IsNullOrWhiteSpace(title) Then
            Throw New ArgumentException("A title is required.", NameOf(title))
        End If
        If pageCount < 1 Then
            Throw New ArgumentOutOfRangeException(NameOf(pageCount))
        End If

        Me.Title = title
        Me.PageCount = pageCount
    End Sub
End Class
```

`Me` means the current object. Keep an object's invariants true: if a book must have a title and at least one page, enforce that when constructing or changing it. Use inheritance for a true “is a” relationship and interfaces when different types need to promise the same behavior. Composition—one object using another—often keeps code easier to change.

### Collections and LINQ

Choose a collection according to how you use the data:

| Need | Collection | Typical use |
| --- | --- | --- |
| Ordered items, size changes | `List(Of T)` | Tasks, products, scores |
| Unique items | `HashSet(Of T)` | Selected tags, visited IDs |
| Look up a value by key | `Dictionary(Of TKey, TValue)` | SKU to product, name to score |
| Fixed-size sequence | Array | A known set of slots |

```vb
Dim scores As New List(Of Integer) From {80, 95, 72}
Dim passing = scores.Where(Function(value) value >= 75) _
                    .OrderByDescending(Function(value) value) _
                    .ToList()
```

LINQ makes filtering, ordering, grouping, and projecting collections concise. Read a query from left to right: choose the source, filter it, shape or order the results, and materialize with `ToList()` when you need a separate list immediately. A deferred query may run when enumerated, so be mindful if its source can change.

### Errors, files, and JSON

Validate expected user input with conditions and `TryParse`. Use exceptions for exceptional failures, and catch only where you can recover, add useful context, or report the problem. Do not silently ignore an exception.

```vb
Try
    Dim text = File.ReadAllText("settings.json")
    Console.WriteLine(text)
Catch ex As IOException
    Console.WriteLine($"Could not read the file: {ex.Message}")
End Try
```

For JSON, define a model class and use `System.Text.Json` serialization methods. Treat file content as untrusted: handle missing files, invalid JSON, and permission errors. Keep secrets such as API keys out of source control; use an appropriate local secret store or deployment configuration.

### Async work and HTTP

An asynchronous method that returns a value usually returns `Task(Of T)` and uses `Async`/`Await`:

```vb
Private Async Function ReadPageAsync(client As HttpClient,
                                     address As String) As Task(Of String)
    Return Await client.GetStringAsync(address)
End Function
```

Await asynchronous IO instead of blocking a UI thread with `.Result` or `.Wait()`. Reuse `HttpClient` rather than creating one for every request. Check HTTP status codes, handle cancellation where it matters, and do not log credentials or private response data.

## Desktop application reminders

In Windows Forms and WPF, UI controls belong to a UI thread. Keep slow file, network, or database work asynchronous so the interface remains responsive. Put business rules in a service or model, then let event handlers call that code and display results. This lets the rules be tested without clicking through a window.

For a `DataGridView`, bind a list or binding source and refresh the displayed data after a change. For WPF, data binding connects a property to a control; implement property-change notification when the UI must react to later changes. Validate form input before saving, show a helpful message, and preserve the user's entered values when an operation fails.

## Testing and debugging reminders

When a result is wrong, first reproduce it with the smallest input. Set a breakpoint near the relevant decision, step through the code, and inspect actual values. A unit test should arrange data, act by calling one behavior, and assert the expected result. Test normal cases, boundary cases, and invalid input. A useful test name describes both condition and outcome, such as `CalculateTotal_WithThreeItems_ReturnsExpectedAmount`.

Tests do not prove a program has no bugs, but they make expected behavior explicit and help detect regressions. Keep tests independent: each test should set up its own data and should not depend on running after another test.

## Glossary

- **Argument:** A value supplied when calling a procedure, such as `CalculateTotal(4D, 3)`.
- **Assembly:** A compiled .NET output, often a `.dll` or `.exe`.
- **Async / Await:** Syntax for composing asynchronous operations without blocking while they wait.
- **Class:** A definition that describes the data and behavior of objects.
- **Constructor:** A special `Sub New` that initializes a new object.
- **Exception:** An object representing an error or unusual failure during execution.
- **Expression:** Code that produces a value, such as `price * quantity`.
- **Interface:** A contract that says which members an implementing type provides.
- **Iteration:** One pass through a loop or collection.
- **LINQ:** Language Integrated Query, a set of operators for working with data sequences.
- **Namespace:** A name grouping that helps organize types and avoid naming conflicts.
- **Nullable value type:** A value type that can also represent the absence of a value, for example `Integer?`.
- **Object:** A runtime instance created from a class or another type.
- **Parameter:** A named input in a procedure definition.
- **Property:** A member for reading or changing an object's data through controlled accessors.
- **Reference type:** A type whose variable refers to an object; it can also be `Nothing`.
- **Value type:** A type whose variable contains its value, such as `Integer` or a structure.
- **Validation:** Checking data against rules before using or saving it.
- **NuGet:** The package manager and package ecosystem commonly used by .NET projects.

## Common beginner mistakes

1. **Using `=` in a condition?** In Visual Basic, `=` compares values and also assigns in assignment statements; context determines its meaning. Write a clear statement and compile often.
2. **Assuming input has the right format?** Console and form input arrives as text. Parse and validate it before calculation.
3. **Using the wrong number type?** Avoid `Double` for currency totals; use `Decimal` and decide how to round for display or storage.
4. **Writing one large procedure?** Extract named functions for validation, calculations, and persistence.
5. **Catching every exception and continuing?** Catch expected failures at a boundary and report or recover; an unexplained empty catch hides defects.
6. **Changing a collection while enumerating it?** Iterate over a copy or use an index-based approach designed for the change.
7. **Blocking asynchronous work?** Use `Await` from an async method, especially in desktop applications.
8. **Putting everything in a UI event handler?** Move reusable rules to a class or service and test them separately.
9. **Committing generated secrets?** Review staged changes and use `.gitignore` or secret-management tools for credentials and local settings.

## Exercises with answers

### Exercise 1: Choose a type

Choose an appropriate type for a product price, a number of seats, and whether a booking is confirmed.

**Answer:** `Decimal` for price, `Integer` for seats, and `Boolean` for confirmation. A price can use a `D` suffix such as `12.50D`.

### Exercise 2: Filter a list

Given `Dim values As New List(Of Integer) From {2, 7, 10, 13}`, produce a new list of even values.

**Answer:** `Dim evens = values.Where(Function(n) n Mod 2 = 0).ToList()`; the result is `{2, 10}`.

### Exercise 3: Handle a missing number

Read text from the user and display a number only when it parses as an integer.

**Answer:**

```vb
Dim input = Console.ReadLine()
Dim result As Integer
If Integer.TryParse(input, result) Then
    Console.WriteLine(result)
Else
    Console.WriteLine("That is not a whole number.")
End If
```

### Exercise 4: Decide where code belongs

A button handler checks whether an order total is valid and calculates a discount. Where should the rules live?

**Answer:** Put order validation and discount calculation in a model or service function. The button handler reads values, calls that function, and presents either the result or a friendly error. This keeps the rule reusable and testable.

## Challenge: build a small study tracker

Create a console application that stores study topics in a `List(Of StudyTopic)`. Each topic should have a non-empty name, a completion flag, and a date last reviewed. Allow a user to add a topic, list topics, mark one complete, and save/load JSON. Reject blank names and invalid menu choices. Separate menu input, topic rules, and file persistence into distinct procedures or classes. Add tests for adding a valid topic, rejecting a blank name, and marking a topic complete.

### One possible solution outline

```vb
Public Class StudyTopic
    Public Property Name As String
    Public Property IsComplete As Boolean
    Public Property LastReviewed As DateTime
End Class

Public Class StudyTopicService
    Private ReadOnly _topics As New List(Of StudyTopic)

    Public ReadOnly Property Topics As IReadOnlyList(Of StudyTopic)
        Get
            Return _topics.AsReadOnly()
        End Get
    End Property

    Public Sub Add(name As String)
        If String.IsNullOrWhiteSpace(name) Then
            Throw New ArgumentException("Topic name is required.", NameOf(name))
        End If

        _topics.Add(New StudyTopic With {
            .Name = name.Trim(),
            .IsComplete = False,
            .LastReviewed = DateTime.Today
        })
    End Sub

    Public Function MarkComplete(name As String) As Boolean
        Dim topic = _topics.FirstOrDefault(
            Function(item) item.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
        If topic Is Nothing Then Return False

        topic.IsComplete = True
        topic.LastReviewed = DateTime.Today
        Return True
    End Function
End Class
```

This is the domain/service portion only. A finished app also needs a menu loop, a JSON persistence class that catches expected IO and JSON errors at the application boundary, and tests. Keep those responsibilities separate; avoid embedding file access inside the `StudyTopic` model. When loading, handle a missing file as an empty tracker and handle invalid JSON with a clear message rather than silently discarding the problem.

## A practical next-learning path

1. Rebuild the console examples without copying, then change the inputs and edge cases.
2. Finish the expense tracker and inventory manager chapters; add a feature such as search or export.
3. Add unit tests before refactoring. Keep a list of bugs the tests reproduce.
4. Build one desktop version in Windows Forms or WPF, keeping business logic outside control event handlers.
5. Add a database only after the in-memory version works. Use parameters for SQL values and avoid concatenating user input into query text.
6. Learn Git basics: inspect status, review a diff, commit small changes, and push to a remote.
7. Read official API documentation when choosing a framework API. Confirm the target .NET version before relying on a feature.
8. Practice reading compiler errors one at a time. Reduce a confusing failure to a small reproducible example.

## Further learning and references

- [Visual Basic documentation](https://learn.microsoft.com/dotnet/visual-basic/)
- [Visual Basic language reference](https://learn.microsoft.com/dotnet/visual-basic/language-reference/)
- [Visual Basic programming guide](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/)
- [.NET documentation](https://learn.microsoft.com/dotnet/)
- [C# and Visual Basic reference for .NET APIs](https://learn.microsoft.com/dotnet/api/)
- [Unit testing in .NET](https://learn.microsoft.com/dotnet/core/testing/)
- [System.Text.Json overview](https://learn.microsoft.com/dotnet/standard/serialization/system-text-json/overview)
- [NuGet documentation](https://learn.microsoft.com/nuget/)

Official documentation evolves as the .NET platform changes. Prefer the documentation version matching your installed SDK, and verify examples in a small project. Keep learning by building, testing, reviewing errors, and improving one focused part at a time.
