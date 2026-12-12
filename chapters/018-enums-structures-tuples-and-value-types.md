# Chapter 018: Enums, Structures, Tuples, and Value Types

Some data is best represented by a small set of named choices; other data is a compact value made of a few related fields. Visual Basic provides `Enum`, `Structure`, and tuple types for these cases. Understanding value semantics helps explain why assigning one value can behave differently from assigning an object reference.

## Learning goals

You will define and use enums, create structures and tuples, choose between value and reference types, understand copying, and avoid using a type that does not match the data’s meaning.

## 1. Enums name a fixed set of choices

An enumeration gives readable names to a set of related constants:

```vb
Enum OrderStatus
    Draft
    Submitted
    Shipped
    Cancelled
End Enum
```

Use the enum member instead of an unexplained number or string:

```vb
Dim status As OrderStatus = OrderStatus.Submitted
If status = OrderStatus.Submitted Then
    Console.WriteLine("The order is being processed.")
End If
```

By default, enum members have underlying integer values beginning at zero. These numeric values are an implementation detail unless you explicitly define and document them. You can assign values when interoperating with a file format or external API, but treat those values as a contract and do not renumber them casually.

Enums improve readability but do not automatically validate data from an external source. Casting an arbitrary integer to an enum can produce a value that has no declared member. Validate with `Enum.IsDefined` where appropriate, or define flag enums intentionally when combinations are allowed.

## 2. Structures group small value-like data

A structure is a value type. It can group related data and behavior:

```vb
Public Structure Point2D
    Public X As Double
    Public Y As Double

    Public Sub New(xValue As Double, yValue As Double)
        X = xValue
        Y = yValue
    End Sub
End Structure
```

Then create a value:

```vb
Dim origin As New Point2D(0, 0)
Dim destination As New Point2D(3, 4)
```

For public, reusable types, properties are generally better than public mutable fields. Newer VB language versions also support record structures in suitable project configurations. The example uses a simple structure to make the idea visible; application models often use classes or immutable records depending on their semantics.

Structures are copied by value when assigned or passed as a `ByVal` parameter. Keep structures small and value-like; a large structure can incur copying overhead and surprising semantics. If an entity needs identity, shared mutable state, inheritance, or a complex lifecycle, prefer a class.

## 3. Tuples for small temporary groupings

Tuples group a small set of values without declaring a custom type:

```vb
Dim result = (Name:="Mina", Score:=93)
Console.WriteLine($"{result.Name}: {result.Score}")
```

Tuple names improve readability. Without names, callers may use `Item1` and `Item2`, which are harder to understand. Tuples are useful for a local calculation or a short-lived helper result. If the values form a meaningful concept used across many parts of a program, declare a named type instead; it documents the contract and can hold validation or behavior.

VB supports tuple deconstruction in applicable language versions:

```vb
Dim (studentName, score) = ("Mina", 93)
Console.WriteLine($"{studentName} scored {score}")
```

Check the language version and target framework when using newer syntax in older projects. A named tuple’s element names are helpful to source readers, but they do not turn the tuple into a distinct domain type.

## 4. Value types and reference types

Built-in numeric types, `Boolean`, `DateTime`, enums, and structures are value types. A variable contains its value. Assigning it copies that value:

```vb
Dim firstScore As Integer = 80
Dim secondScore As Integer = firstScore
secondScore = 95
' firstScore remains 80
```

Classes and arrays are reference types. A variable contains a reference to an object. Assignment copies the reference, so both variables can refer to the same object:

```vb
Dim firstValues As Integer() = {1, 2}
Dim secondValues As Integer() = firstValues
secondValues(0) = 9
' firstValues(0) is also 9
```

This distinction is about copy behavior, not about whether a type is “better.” Use a value type when copying the complete value should create an independent value. Use a reference type when identity and shared object behavior are part of the design.

## 5. Nullable value types

A value type normally cannot represent absence. A nullable form can:

```vb
Dim chosenStatus As OrderStatus? = Nothing
chosenStatus = OrderStatus.Draft
```

Check `HasValue` before accessing `.Value`. Nullable values are useful when a field is optional, but do not use them to avoid deciding what “missing” means. Sometimes an explicit `Unknown` enum member or a separate status is clearer.

## 6. Flags enums

An enum can represent combinable options using the `<Flags>` attribute and powers-of-two values:

```vb
<Flags>
Enum FilePermissions
    None = 0
    Read = 1
    Write = 2
    Execute = 4
End Enum
```

Combine flags with `Or` and test with `And`:

```vb
Dim permissions As FilePermissions = FilePermissions.Read Or FilePermissions.Write
Dim canWrite As Boolean = (permissions And FilePermissions.Write) = FilePermissions.Write
```

Do not use flags for mutually exclusive states such as Draft or Shipped. A flags enum is for independent capabilities that can be combined. Document each flag and avoid overlapping values.

## 7. Choose a representation by meaning

Ask what the data represents:

- A fixed state or category? Consider an enum.
- A small, compact, value-like grouping? Consider a structure.
- A temporary grouping returned from one method? A named tuple may work.
- A domain concept used widely or carrying identity and behavior? Create a class or record.

Clarity is more important than minimizing the number of declarations. A named `Money` or `Coordinate` type may be safer than passing several unlabelled decimal or tuple values throughout a large application.

## Complete example: delivery estimate

```vb
Option Strict On

Enum DeliverySpeed
    Standard
    Express
End Enum

Structure DeliveryQuote
    Public Days As Integer
    Public Cost As Decimal

    Public Sub New(daysValue As Integer, costValue As Decimal)
        Days = daysValue
        Cost = costValue
    End Sub
End Structure

Module Program
    Function QuoteFor(speed As DeliverySpeed) As DeliveryQuote
        Select Case speed
            Case DeliverySpeed.Standard
                Return New DeliveryQuote(5, 4.5D)
            Case DeliverySpeed.Express
                Return New DeliveryQuote(2, 12D)
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(speed))
        End Select
    End Function

    Sub Main()
        Dim quote As DeliveryQuote = QuoteFor(DeliverySpeed.Express)
        Console.WriteLine($"Estimated days: {quote.Days}")
        Console.WriteLine($"Delivery cost: {quote.Cost:C}")
    End Sub
End Module
```

The enum makes the input choices clear. The structure groups two values that describe one quote. For a larger system, immutable properties and a named class or record may be more appropriate.

## Exercises

1. Why is `OrderStatus.Shipped` clearer than the integer `2`?
2. If `scoreB` is assigned from `scoreA` and then changed, does `scoreA` change?
3. If two array variables refer to the same array and one element is changed, what does the other variable observe?
4. When is a tuple appropriate, and when should a named type be used?
5. What does the `<Flags>` attribute communicate about an enum?
6. How should you safely read a nullable enum value?

### Exercise answers

1. The enum member states its meaning; the integer does not explain which status it represents.
2. No, integers are value types and assignment copies the value.
3. It observes the changed element because both variables refer to the same array object.
4. Tuples work for small temporary groupings; use a named type for a stable domain concept, public contract, or behavior-rich model.
5. Members represent independent bit flags that can be combined, rather than mutually exclusive alternatives.
6. Check `HasValue`; then read `.Value`, or use a fallback when that is the intended behavior.

## Challenge: permission check

Create a flags enum with read, write, and delete options. Give a user read and write access but not delete access. Print whether each capability is present.

### Sample solution

```vb
Option Strict On

<Flags>
Enum Access
    None = 0
    Read = 1
    Write = 2
    Delete = 4
End Enum

Module Program
    Sub Main()
        Dim userAccess As Access = Access.Read Or Access.Write
        Console.WriteLine($"Read: {(userAccess And Access.Read) = Access.Read}")
        Console.WriteLine($"Write: {(userAccess And Access.Write) = Access.Write}")
        Console.WriteLine($"Delete: {(userAccess And Access.Delete) = Access.Delete}")
    End Sub
End Module
```

For real authorization, do not rely only on a client-side enum. Enforce permissions at the trusted service boundary and verify that combinations are valid for the account.

## Key takeaways

- Enums replace unexplained values with meaningful named choices.
- Structures and tuples group values; use each only when its semantics fit.
- Value-type assignment copies the value; reference-type assignment copies a reference.
- Nullable value types represent an absent value and must be checked before access.
- Flags enums combine independent bit options and should use distinct powers of two.

## References

- [Enumerations in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/constants-enums/enumerations)
- [Structures](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/data-types/structures)
- [Value types and reference types](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/data-types/value-types-and-reference-types)
- [Tuple types](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/data-types/tuples)
