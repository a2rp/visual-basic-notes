# Chapter 019: Classes, Objects, Fields, Properties, and Methods

Object-oriented programs group related data and behavior into types. A class describes a kind of object; an object is one instance of that class. This chapter introduces classes, fields, properties, methods, object creation, and the relationship between an object variable and the object it references.

## Learning goals

You will define a class, create objects with `New`, add fields and properties, write instance methods, understand `Nothing`, and recognize when a class is useful. Constructors and stronger encapsulation are developed in Chapter 020.

## 1. A class is a blueprint

A class declares the members that its objects have:

```vb
Public Class Product
    Public Property Name As String
    Public Property Price As Decimal
End Class
```

Create an object using `New`:

```vb
Dim tea As New Product()
tea.Name = "Green tea"
tea.Price = 5.25D
Console.WriteLine($"{tea.Name}: {tea.Price:C}")
```

`Product` is the type; `tea` is a variable that refers to one object instance. Another product object has its own property values. A class can also define actions that operate on its data.

## 2. Fields and properties

A field is a variable declared in a class. A property looks like a value to callers but can control how it is read or changed. Public auto-properties are a convenient starting point:

```vb
Public Property Quantity As Integer
```

The compiler supplies storage for an auto-property. A field is often kept `Private` as an implementation detail behind a property. Public fields make it harder to add validation or change implementation later. A simple class can use auto-properties, while a class with important rules should protect its state as shown in Chapter 020.

Properties can be read-only or have different accessibility for getting and setting:

```vb
Public Property Name As String
Public ReadOnly Property Category As String
```

`Public` members are part of a type’s external contract; `Private` members are only used inside the class. Choose visibility intentionally.

## 3. Methods describe behavior

An instance method is a `Sub` or `Function` declared inside a class. It can use the object’s properties:

```vb
Public Class Product
    Public Property Name As String
    Public Property Price As Decimal
    Public Property Quantity As Integer

    Public Function CalculateValue() As Decimal
        Return Price * Quantity
    End Function
End Class
```

Call a method on an instance:

```vb
Dim item As New Product() With {
    .Name = "Notebook",
    .Price = 2.5D,
    .Quantity = 4
}
Console.WriteLine(item.CalculateValue())
```

The `With` initializer sets properties as the object is created. Use methods to express actions or calculations that belong naturally to the object. A method should not unexpectedly modify unrelated global state.

## 4. Create multiple objects and understand references

Each call to `New Product()` creates a distinct object:

```vb
Dim first As New Product() With {.Name = "Tea", .Price = 4D, .Quantity = 2}
Dim second As New Product() With {.Name = "Rice", .Price = 30D, .Quantity = 1}
```

The two objects have their own property values. Updating `first.Quantity` does not change `second.Quantity`. However, assigning an object variable to another copies the reference:

```vb
Dim aliasForFirst As Product = first
aliasForFirst.Quantity = 10
' first.Quantity is now 10: both variables refer to the same object.
```

This differs from assigning a simple value type such as `Integer`. If you need a separate object, create another instance or implement an explicit copy operation. Do not confuse an alias with a clone.

## 5. `Nothing` and object references

A class variable can be `Nothing`, meaning it currently refers to no object:

```vb
Dim selectedProduct As Product = Nothing
If selectedProduct Is Nothing Then
    Console.WriteLine("Choose a product first.")
End If
```

Accessing a member through a `Nothing` reference throws `NullReferenceException`. Check for absence at meaningful boundaries or design APIs so required objects are supplied. Avoid scattering redundant checks where an invariant guarantees a reference exists.

## 6. Shared members versus instance members

Instance properties and methods belong to one object. A `Shared` member belongs to the type and does not need an object instance:

```vb
Public Class UnitConverter
    Public Shared Function KilometersToMeters(kilometers As Decimal) As Decimal
        Return kilometers * 1000D
    End Function
End Class

Dim meters As Decimal = UnitConverter.KilometersToMeters(2D)
```

Use `Shared` for behavior that truly applies to the type as a whole, such as a stateless conversion. Avoid `Shared` mutable state as a shortcut for global storage; it can create concurrency and testing problems.

## 7. Model a clear concept

Classes are useful when several values and behaviors belong together. A `ShoppingCart` can own items and calculate totals; a `TemperatureReading` can contain a value, unit, and time. Avoid making a class for every single variable or using one as a bag of unrelated public values.

Name classes with nouns (`Product`, `Invoice`) and methods with actions (`CalculateTotal`, `AddItem`). Keep a class cohesive. If it performs unrelated tasks such as user prompts, database access, and formatting, split responsibilities as the project grows.

As a project grows, put each important public class in its own source file and use namespaces to prevent naming collisions. A namespace groups related types; the file name itself does not automatically create the namespace. A class named `Product` in `Store.Catalog` can coexist with a different `Product` in another namespace. Use `Imports` to avoid repeating long qualified names, but do not import so many namespaces that a type’s origin becomes unclear. Keep the folder structure consistent with the project’s conventions.

Uninitialized auto-properties have default values: numeric values start at zero, Boolean values at `False`, and reference properties at `Nothing`. Those defaults may be valid for a learning object, but they may violate a business rule. The next chapter shows how constructors can ensure that a newly created object starts in a valid state.

## Complete example: product line

```vb
Option Strict On

Public Class Product
    Public Property Name As String
    Public Property UnitPrice As Decimal
    Public Property Quantity As Integer

    Public Function CalculateLineTotal() As Decimal
        Return UnitPrice * Quantity
    End Function

    Public Function Describe() As String
        Return $"{Name} x {Quantity}: {CalculateLineTotal():C}"
    End Function
End Class

Module Program
    Sub Main()
        Dim product As New Product() With {
            .Name = "Pencil",
            .UnitPrice = 0.75D,
            .Quantity = 6
        }
        Console.WriteLine(product.Describe())
    End Sub
End Module
```

This example is intentionally small. Since the properties are public and can hold invalid values, a production class should validate them or expose a controlled creation method. The next chapter adds constructors and encapsulation.

## Exercises

1. What is the difference between a class and an object?
2. Create a class named `Book` with `Title` and `PageCount` properties.
3. Why are properties often preferred to public fields?
4. If `copy = original` for a class reference, does it create a new object?
5. What happens if a program calls a property through a reference that is `Nothing`?
6. When is a `Shared` method appropriate?

### Exercise answers

1. A class defines a type’s shape and behavior; an object is one instance created from that type.
2. Declare `Public Class Book`, its two public properties, then `End Class`.
3. A property can validate or control access and preserves the ability to change internal storage while keeping a clear public API.
4. No. It copies the reference, so both variables point to the same object.
5. A `NullReferenceException` occurs; check or prevent the missing reference before access.
6. When behavior belongs to the type and does not depend on instance data, such as a stateless conversion helper.

## Challenge: bank account model

Create a `BankAccount` class with an account holder, balance, `Deposit` method, and `Describe` method. Reject nonpositive deposits. For now, simple public properties are acceptable; a later chapter protects balance more strongly.

### Sample solution

```vb
Option Strict On

Public Class BankAccount
    Public Property Holder As String
    Public Property Balance As Decimal

    Public Sub Deposit(amount As Decimal)
        If amount <= 0D Then
            Throw New ArgumentOutOfRangeException(NameOf(amount), "Deposit must be positive.")
        End If
        Balance += amount
    End Sub

    Public Function Describe() As String
        Return $"{Holder}: {Balance:C}"
    End Function
End Class

Module Program
    Sub Main()
        Dim account As New BankAccount() With {.Holder = "Ari", .Balance = 100D}
        account.Deposit(25D)
        Console.WriteLine(account.Describe())
    End Sub
End Module
```

Because `Balance` is assigned directly, this is not a secure banking design. It is a learning example; encapsulation will move the invariant inside the class.

## Key takeaways

- A class defines a reusable type; each `New` call creates an object instance.
- Properties expose state; methods express behavior related to that state.
- Class variables hold references, so assignment can create aliases to one object.
- Check for `Nothing` when absence is possible, and use `Shared` only for type-level behavior.
- Model one clear concept and protect important rules inside the type.

## References

- [Classes and objects](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/objects-and-classes/)
- [Properties](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/properties)
- [Procedures and methods](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/)
