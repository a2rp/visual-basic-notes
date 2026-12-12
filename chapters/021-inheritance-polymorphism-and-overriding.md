# Chapter 021: Inheritance, Polymorphism, and Overriding

Inheritance lets one class reuse and specialize another class’s behavior. Polymorphism lets code work through a base type while the object’s actual derived type supplies its overridden behavior. These features are useful when types share a genuine “is a” relationship, but composition is often simpler when one object merely uses another.

## Learning goals

You will define base and derived classes, use `Inherits`, override `Overridable` methods, create abstract members with `MustInherit` and `MustOverride`, use `MyBase`, and understand substitutability and inheritance tradeoffs.

## 1. Base classes and derived classes

A base class defines shared members. A derived class inherits them and can add specialized behavior:

```vb
Public Class Person
    Public Property Name As String

    Public Sub Introduce()
        Console.WriteLine($"I am {Name}.")
    End Sub
End Class

Public Class Student
    Inherits Person

    Public Property Course As String
End Class
```

`Inherits` appears near the start of a class declaration. In VB, a class can inherit from only one base class, though it can implement multiple interfaces. `Student` inherits `Name` and `Introduce`, and it adds `Course`.

Inheritance should express a true subtype relationship: every `Student` should be usable wherever a `Person` is expected. Do not inherit just to reuse a few lines of code; a helper method or composition may fit better.

## 2. Overridable behavior

A base method marked `Overridable` can be replaced in a derived class with `Overrides`:

```vb
Public Class Notification
    Public Overridable Function FormatMessage() As String
        Return "You have a notification."
    End Function
End Class

Public Class EmailNotification
    Inherits Notification

    Public Overrides Function FormatMessage() As String
        Return "You have a new email."
    End Function
End Class
```

If a base method is not declared overridable, it cannot be overridden. Use `NotOverridable Overrides` to override a member and prevent further subclasses from replacing it. A `NotInheritable` class cannot be used as a base class.

## 3. Polymorphism through a base reference

A variable typed as the base class can refer to a derived instance. When you call an overridden member, the runtime selects the implementation belonging to the actual object:

```vb
Dim message As Notification = New EmailNotification()
Console.WriteLine(message.FormatMessage())
```

The output is “You have a new email.” even though the variable is typed `Notification`. This allows a list of different notification types to be processed uniformly:

```vb
Dim messages As Notification() = {
    New Notification(),
    New EmailNotification()
}
For Each item As Notification In messages
    Console.WriteLine(item.FormatMessage())
Next
```

Polymorphism is most useful when callers depend on a stable base contract and do not need to inspect the concrete type. Repeated `TypeOf` checks and casts may indicate the base class or interface needs a better operation.

## 4. Abstract base classes

An abstract class is declared `MustInherit` and cannot be instantiated directly. A `MustOverride` member has no implementation in the base class; each concrete derived class must implement it:

```vb
Public MustInherit Class Shape
    Public MustOverride Function Area() As Double
End Class
```

A derived class provides the required behavior:

```vb
Public Class Rectangle
    Inherits Shape
    Public Property Width As Double
    Public Property Height As Double

    Public Overrides Function Area() As Double
        Return Width * Height
    End Function
End Class
```

An abstract class can also contain implemented methods and shared state. Use one when related derived types share meaningful behavior or state and must fulfill a common contract.

## 5. Calling base behavior with `MyBase`

`MyBase` refers to the base-class part of the current object. A constructor can call a base constructor with `MyBase.New(...)`, and an override can call the base implementation:

```vb
Public Class Notification
    Public Overridable Function FormatMessage() As String
        Return "Notice"
    End Function
End Class

Public Class EmailNotification
    Inherits Notification

    Public Overrides Function FormatMessage() As String
        Return MyBase.FormatMessage() & ": email received"
    End Function
End Class
```

Use base behavior when it remains correct and the derived class adds a clear specialization. Avoid calling a base method if the derived type must completely replace its meaning.

## 6. Substitutability and design cautions

A derived class should honor the assumptions of its base class. If callers expect a method to succeed for all valid base instances, a subtype should not unexpectedly reject ordinary cases or weaken important guarantees. This is often described as substitutability.

Inheritance creates a strong dependency: changes to the base class can affect every derived class. Deep hierarchies are hard to understand. Avoid using inheritance for optional features such as logging, caching, or sending an email after a task; those behaviors often compose better as separate services or interfaces.

Keep base classes small and stable. Expose only operations that all subtypes can meaningfully provide. Prefer `MustInherit` when the base is incomplete by itself; prefer an interface when you need a contract without shared state or implementation.

## 7. Narrowing and runtime type checks

A base reference can be widened from a derived type automatically. Going back to a derived type requires a safe check or cast:

```vb
If TypeOf message Is EmailNotification Then
    Dim email As EmailNotification = DirectCast(message, EmailNotification)
    Console.WriteLine(email.FormatMessage())
End If
```

Use a type check only when concrete-specific behavior is truly required. Frequent narrowing suggests that code depends on details not included in the shared contract. Avoid `CType` or `DirectCast` when a polymorphic method or interface can express the need.

## Complete example: shapes

```vb
Option Strict On

Public MustInherit Class Shape
    Public MustOverride Function Area() As Double

    Public Overridable Function Describe() As String
        Return $"Area: {Area():F2}"
    End Function
End Class

Public Class Circle
    Inherits Shape
    Public Property Radius As Double

    Public Overrides Function Area() As Double
        Return Math.PI * Radius * Radius
    End Function
End Class

Public Class Rectangle
    Inherits Shape
    Public Property Width As Double
    Public Property Height As Double

    Public Overrides Function Area() As Double
        Return Width * Height
    End Function
End Class

Module Program
    Sub Main()
        Dim shapes As Shape() = {
            New Circle() With {.Radius = 2},
            New Rectangle() With {.Width = 3, .Height = 4}
        }
        For Each shape As Shape In shapes
            Console.WriteLine(shape.Describe())
        Next
    End Sub
End Module
```

`Describe` calls `Area`, which is dispatched to the actual shape. For production geometry, properties should validate positive dimensions, and numeric precision requirements should be documented.

## Exercises

1. What keyword declares the base class of a VB class?
2. What must a base member have before a derived class can replace it using `Overrides`?
3. Why can `Dim item As Notification = New EmailNotification()` call the email implementation?
4. What does `MustInherit` mean?
5. Give one sign that a design may be using inheritance where composition would fit better.
6. Why should a derived type honor the base type’s guarantees?

### Exercise answers

1. `Inherits`.
2. The base member must be `Overridable` (or `MustOverride` for an abstract member).
3. The variable references an `EmailNotification` object, so virtual dispatch selects the override for that runtime type.
4. The class is abstract and cannot be instantiated directly.
5. A deep hierarchy for optional features, or repeated type checks and casts to use the real behavior, suggests composition or a better contract.
6. Callers rely on those guarantees when they work with the base type; breaking them makes the subtype unsafe to substitute.

## Challenge: payment methods

Define an abstract `PaymentMethod` with a `ProcessPayment(amount)` function. Create `CardPayment` and `GiftCardPayment` implementations with clear messages. Store both as `PaymentMethod` values and process them through one loop. Validate that the amount is positive.

### Sample solution

```vb
Option Strict On

Public MustInherit Class PaymentMethod
    Public MustOverride Function ProcessPayment(amount As Decimal) As String
End Class

Public Class CardPayment
    Inherits PaymentMethod
    Public Overrides Function ProcessPayment(amount As Decimal) As String
        If amount <= 0D Then Throw New ArgumentOutOfRangeException(NameOf(amount))
        Return $"Card payment approved for {amount:C}."
    End Function
End Class

Public Class GiftCardPayment
    Inherits PaymentMethod
    Public Overrides Function ProcessPayment(amount As Decimal) As String
        If amount <= 0D Then Throw New ArgumentOutOfRangeException(NameOf(amount))
        Return $"Gift card charged {amount:C}."
    End Function
End Class

Module Program
    Sub Main()
        Dim methods As PaymentMethod() = {New CardPayment(), New GiftCardPayment()}
        For Each method As PaymentMethod In methods
            Console.WriteLine(method.ProcessPayment(20D))
        Next
    End Sub
End Module
```

The sample demonstrates polymorphism only; a real payment integration must never treat a printed message as proof of a successful charge. Use a trusted payment provider and handle its result securely.

## Key takeaways

- `Inherits` derives from one base class; `Overrides` supplies specialized behavior.
- `Overridable` and `MustOverride` define replaceable contracts; `MustInherit` prevents direct construction.
- A base-typed reference can call behavior selected from the object’s runtime type.
- Use inheritance for genuine substitutable relationships, not merely code reuse.
- Keep hierarchies shallow, contracts stable, and validation consistent across subtypes.

## References

- [Inheritance in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/objects-and-classes/inheritance)
- [Overriding properties and methods](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/objects-and-classes/how-to-override-properties-and-methods)
- [MustInherit and NotInheritable](https://learn.microsoft.com/dotnet/visual-basic/language-reference/modifiers/mustinherit)
