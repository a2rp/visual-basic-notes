# Chapter 023: Generics and Reusable Types

Generics let a type or procedure work with different data types while preserving compile-time type checking. Instead of writing separate storage code for integers, strings, and products, a generic collection can be parameterized with the element type. This chapter explains type parameters, generic methods and classes, constraints, and practical design choices.

## Learning goals

You will read generic type syntax such as `List(Of String)`, write a generic method and class, understand constraints, avoid unnecessary `Object` casts, and use type parameters to build reusable code safely.

## 1. Type parameters and generic types

The .NET collections use generics. `List(Of T)` means a list whose element type is supplied by the caller:

```vb
Dim scores As New List(Of Integer) From {85, 92, 78}
Dim names As New List(Of String) From {"Asha", "Dev"}
```

The `Of Integer` or `Of String` part fills the type parameter `T`. The compiler checks that values added to `scores` are integers and that values read from it are integers. This avoids manually storing everything as `Object` and casting it later.

Older non-generic collections store `Object`. That allows mixed values and shifts errors to runtime. Prefer generic collection types such as `List(Of T)`, `Dictionary(Of TKey, TValue)`, and `HashSet(Of T)` for ordinary application code.

## 2. Write a generic method

A generic method declares a type parameter using `Of T`:

```vb
Function FirstOrDefaultValue(Of T)(items As IEnumerable(Of T)) As T
    For Each item As T In items
        Return item
    Next
    Return Nothing
End Function
```

This method returns the first item or the default value for `T`. The default may be `Nothing`, zero, or `False` depending on the type, so a caller may not be able to distinguish “no item” from a real default value. A more explicit design could return a Boolean and an output value, a nullable value type for suitable value types, or a result object that represents success and absence.

The compiler can infer the type argument from the input in many calls:

```vb
Dim firstName As String = FirstOrDefaultValue(names)
```

Explicit type arguments can make intent clear:

```vb
Dim firstScore As Integer = FirstOrDefaultValue(Of Integer)(scores)
```

## 3. Write a generic class

A generic class stores or processes values of a chosen type:

```vb
Public Class Box(Of T)
    Public Property Value As T

    Public Sub New(value As T)
        Me.Value = value
    End Sub
End Class

Dim numberBox As New Box(Of Integer)(42)
Dim nameBox As New Box(Of String)("Mira")
```

Each constructed type, such as `Box(Of Integer)` and `Box(Of String)`, is strongly typed. A class with only a `Value` property may not be useful by itself, but it demonstrates how `T` flows through members. Generic types become valuable when they implement reusable behavior such as caching, mapping, result handling, or data structures.

## 4. Constraints describe what `T` must support

Without a constraint, generic code can use only operations valid for every possible `T`, such as assignment and passing values around. A constraint adds a requirement:

```vb
Function Larger(Of T As IComparable(Of T))(first As T, second As T) As T
    If first.CompareTo(second) >= 0 Then Return first
    Return second
End Function
```

The `IComparable(Of T)` constraint promises that `T` can compare itself to another `T`. Other constraints include `Class` (reference type), `Structure` (value type), an interface or base class, and `New` (a public parameterless constructor).

Multiple constraints can be combined:

```vb
Function CreateDefault(Of T As {Class, New})() As T
    Return New T()
End Function
```

Use constraints only when an algorithm requires the capability. Avoid over-constraining a method, because that reduces the types it can accept.

## 5. Generic interfaces

Interfaces may have type parameters too. `IEnumerable(Of T)` represents a sequence of values of type `T`; `IComparable(Of T)` represents a same-type comparison contract. A generic interface can describe a reusable relationship:

```vb
Public Interface IRepository(Of T)
    Function FindById(id As Integer) As T
    Sub Save(item As T)
End Interface
```

Real repository designs may need asynchronous methods, not-found behavior, cancellation, and persistence-specific contracts. Keep an interface focused and do not create abstractions without a real reason. Generic parameters make a contract reusable without losing the type of its data.

## 6. Generic result type example

A result type can carry either a value or a failure message. This is a simplified example; production code may need richer error categories and immutable properties:

```vb
Public Class Result(Of T)
    Public ReadOnly Property IsSuccess As Boolean
    Public ReadOnly Property Value As T
    Public ReadOnly Property ErrorMessage As String

    Private Sub New(success As Boolean, value As T, errorMessage As String)
        IsSuccess = success
        Me.Value = value
        Me.ErrorMessage = errorMessage
    End Sub

    Public Shared Function Success(value As T) As Result(Of T)
        Return New Result(Of T)(True, value, Nothing)
    End Function

    Public Shared Function Failure(message As String) As Result(Of T)
        Return New Result(Of T)(False, Nothing, message)
    End Function
End Class
```

This design requires thought for value types: `Nothing` becomes the default value, so `IsSuccess` must control whether `Value` is meaningful. A stronger type can make invalid states harder to represent by exposing separate success and error variants, depending on the language features available.

## 7. Generics and performance

Generics improve type safety and can avoid boxing value types in many collection scenarios. They do not automatically make every algorithm faster. Complexity still matters: searching a list is generally linear, while a dictionary lookup is usually faster on average for key-based access. Choose the data structure based on operations and measure real performance when needed.

Do not use generics just because they look advanced. If a function only handles one type and is not expected to be reused, a normal typed procedure is simpler. A good generic abstraction has a clear invariant and works naturally for several types.

## Complete example: generic display helper

```vb
Option Strict On

Module Program
    Function JoinForDisplay(Of T)(items As IEnumerable(Of T), separator As String) As String
        If items Is Nothing Then Throw New ArgumentNullException(NameOf(items))
        Return String.Join(separator, items)
    End Function

    Sub Main()
        Dim scores As Integer() = {80, 90, 100}
        Dim topics As String() = {"types", "loops", "classes"}
        Console.WriteLine(JoinForDisplay(scores, ", "))
        Console.WriteLine(JoinForDisplay(topics, " | "))
    End Sub
End Module
```

The method accepts any sequence of `T`, while `String.Join` converts values for display. In a real system, use an explicit formatter if an element’s default `ToString` output is not appropriate for users.

## Exercises

1. What does `List(Of String)` tell the compiler about its elements?
2. Why is a generic collection safer than a collection of `Object`?
3. What does the constraint `T As IComparable(Of T)` allow a generic method to do?
4. Why can returning `Nothing` from a generic method be ambiguous?
5. When should you avoid creating a generic abstraction?
6. Name two common generic .NET types.

### Exercise answers

1. The list holds strings; adding an unrelated type is rejected at compile time.
2. It keeps element types known and avoids unsafe casts and many runtime type errors.
3. It can call the comparison contract’s `CompareTo` method on values of `T`.
4. `Nothing` may mean absence for a reference type but the default zero/false value for a value type.
5. When the code serves only one known type and generalizing adds complexity without a real reuse need.
6. `List(Of T)`, `Dictionary(Of TKey, TValue)`, `HashSet(Of T)`, and `IEnumerable(Of T)` are examples.

## Challenge: generic maximum

Write a function that returns the largest value in a nonempty sequence of comparable values. Reject a missing sequence and throw a clear exception for an empty sequence. Test it with integers and strings.

### Sample solution

```vb
Option Strict On

Module Program
    Function Maximum(Of T As IComparable(Of T))(items As IEnumerable(Of T)) As T
        If items Is Nothing Then Throw New ArgumentNullException(NameOf(items))
        Using iterator As IEnumerator(Of T) = items.GetEnumerator()
            If Not iterator.MoveNext() Then
                Throw New ArgumentException("At least one item is required.", NameOf(items))
            End If

            Dim currentMaximum As T = iterator.Current
            While iterator.MoveNext()
                If iterator.Current.CompareTo(currentMaximum) > 0 Then
                    currentMaximum = iterator.Current
                End If
            End While
            Return currentMaximum
        End Using
    End Function

    Sub Main()
        Console.WriteLine(Maximum(New Integer() {4, 9, 2}))
        Console.WriteLine(Maximum(New String() {"apple", "pear", "banana"}))
    End Sub
End Module
```

String ordering follows its comparison implementation and may not be the user-facing culture-specific sort you want. For such needs, accept an explicit comparer. That is another generic design lesson: state the comparison rule rather than relying on an unstated assumption.

## Key takeaways

- Generics preserve type information while allowing reusable code.
- Type parameters appear in generic classes, methods, interfaces, and collections.
- Constraints promise capabilities that generic code can safely use.
- Default values such as `Nothing` may not express absence clearly for every `T`.
- Generalize only when the abstraction is useful for more than one concrete case.

## References

- [Generics in .NET](https://learn.microsoft.com/dotnet/standard/generics/)
- [Generic types in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/data-types/generic-types)
- [Constraints on type parameters](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/data-types/constraints-on-type-parameters)
- [IEnumerable(Of T)](https://learn.microsoft.com/dotnet/api/system.collections.generic.ienumerable-1)
