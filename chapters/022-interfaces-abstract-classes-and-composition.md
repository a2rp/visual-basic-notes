# Chapter 022: Interfaces, Abstract Classes, and Composition

An interface defines a capability that different types can provide. An abstract class can define a partially implemented family of types. Composition builds behavior by placing collaborating objects inside another object. These are related tools for making code reusable without tying every caller to one concrete class.

## Learning goals

You will declare and implement an interface, use an abstract base type, depend on a contract, compose objects, and choose among inheritance, interfaces, and composition.

## 1. Define an interface contract

An interface describes members that implementing types promise to provide. It generally declares what callers can do, not how the implementation performs it:

```vb
Public Interface INotifier
    Sub Send(message As String)
End Interface
```

The `I` prefix is a common .NET naming convention for interfaces. A concrete class implements the interface with `Implements` and marks each member implementation:

```vb
Public Class ConsoleNotifier
    Implements INotifier

    Public Sub Send(message As String) Implements INotifier.Send
        Console.WriteLine(message)
    End Sub
End Class
```

The contract allows callers to use any `INotifier`, regardless of whether it writes to a console, sends email, or records to a test list. A class may implement multiple interfaces, unlike class inheritance where there is one base class.

## 2. Use an interface-typed parameter

Depend on the capability that a procedure needs:

```vb
Public Class ReminderService
    Private ReadOnly _notifier As INotifier

    Public Sub New(notifier As INotifier)
        If notifier Is Nothing Then Throw New ArgumentNullException(NameOf(notifier))
        _notifier = notifier
    End Sub

    Public Sub Remind(message As String)
        _notifier.Send(message)
    End Sub
End Class
```

`ReminderService` does not need to know the concrete notifier. This makes the class easier to reuse and test. The object supplied by the caller determines what happens when `Send` is invoked.

Passing a dependency into a constructor is a simple form of dependency injection. It makes the dependency visible instead of having the service create a concrete notifier internally. For a small program, create the objects in `Main`; larger applications can use a composition root or dependency injection container.

## 3. Interface versus abstract class

Choose an interface when you need a contract that unrelated types can implement, or when the contract should not prescribe shared state. Choose an abstract class (`MustInherit`) when related types share code or state and there is a meaningful base relationship. A derived class can inherit only one base class but can implement multiple interfaces.

Modern .NET interfaces may include default implementations and other members depending on runtime and language support, but beginner examples should not depend on advanced features unless the target supports them. The central idea remains: an interface describes a capability, and implementations fulfill it.

Avoid huge interfaces with unrelated responsibilities. A type that needs to implement many irrelevant methods often signals that the contract should be split into smaller capabilities.

## 4. Composition: build behavior from collaborators

Composition means one object contains or uses other objects. For example, an order service can use a notifier and a pricing policy rather than inherit from either one:

```vb
Public Class OrderService
    Private ReadOnly _notifier As INotifier

    Public Sub New(notifier As INotifier)
        _notifier = notifier
    End Sub

    Public Sub PlaceOrder(orderNumber As String)
        ' Save the order here.
        _notifier.Send($"Order {orderNumber} was placed.")
    End Sub
End Class
```

Composition keeps optional behavior replaceable. To add a different notification mechanism, supply another implementation instead of changing a deep inheritance hierarchy. The service remains responsible for order behavior; the notifier remains responsible for sending a message.

## 5. Abstract class with shared behavior

An abstract class is useful when related implementations share state or a common algorithm:

```vb
Public MustInherit Class ReportExporter
    Public Function Export(title As String) As String
        Return AddHeader(title) & Environment.NewLine & ExportBody()
    End Function

    Protected MustOverride Function ExportBody() As String

    Private Function AddHeader(title As String) As String
        Return $"Report: {title}"
    End Function
End Class
```

The base class supplies the overall `Export` algorithm and requires derived classes to provide the body format. `Protected` makes a member available to derived classes while hiding it from ordinary callers. A derived type overrides the `MustOverride` member. This approach is sometimes called a template method pattern.

Do not use an abstract base class when unrelated classes merely need the same capability; an interface may fit better. Do not make every class abstract just to anticipate possible extensions.

## 6. Test implementations and loose coupling

An interface makes it possible to create a simple test implementation:

```vb
Public Class MemoryNotifier
    Implements INotifier
    Public Property LastMessage As String

    Public Sub Send(message As String) Implements INotifier.Send
        LastMessage = message
    End Sub
End Class
```

A test can pass `MemoryNotifier` to `ReminderService`, call `Remind`, and assert the stored message. It does not need to send a real email or depend on a console. This is one benefit of programming to a useful contract.

Do not create an interface for every class automatically. Interfaces are most useful when there is a real boundary, multiple implementations, a test seam, or a stable contract between components. Unnecessary abstractions add names and indirection without improving the design.

## 7. Visibility and contract stability

Public interfaces can be implemented by code outside your project. Adding a required member may break those implementations. Keep interfaces focused and stable. If a capability is optional, consider a separate interface rather than adding a method that some implementations cannot fulfill.

Members declared in an interface are generally public contract members. The implementation can use explicit interface implementation syntax in VB, but begin with public members marked `Implements` so the relationship is easy to see. Use namespaces to group contracts with the application area that owns them.

## Complete example: notification service

```vb
Option Strict On

Public Interface INotifier
    Sub Send(message As String)
End Interface

Public Class ConsoleNotifier
    Implements INotifier

    Public Sub Send(message As String) Implements INotifier.Send
        Console.WriteLine($"NOTICE: {message}")
    End Sub
End Class

Public Class ReminderService
    Private ReadOnly _notifier As INotifier

    Public Sub New(notifier As INotifier)
        If notifier Is Nothing Then Throw New ArgumentNullException(NameOf(notifier))
        _notifier = notifier
    End Sub

    Public Sub SendWelcome(name As String)
        If String.IsNullOrWhiteSpace(name) Then
            Throw New ArgumentException("Name is required.", NameOf(name))
        End If
        _notifier.Send($"Welcome, {name.Trim()}!")
    End Sub
End Class

Module Program
    Sub Main()
        Dim notifier As INotifier = New ConsoleNotifier()
        Dim service As New ReminderService(notifier)
        service.SendWelcome("Nila")
    End Sub
End Module
```

The service depends on the interface. Later, a file, email, or test implementation can replace `ConsoleNotifier` without changing `ReminderService`.

## Exercises

1. What does an interface describe?
2. How many base classes can a VB class inherit, and how many interfaces can it implement?
3. Why can constructor injection make a service easier to test?
4. When might an abstract class be more suitable than an interface?
5. What is composition?
6. Why should an interface stay focused?

### Exercise answers

1. A contract or capability that implementing types promise to provide.
2. One base class and multiple interfaces.
3. A test can supply a fake implementation rather than invoking a real network, file, or UI dependency.
4. When related derived types share state or implemented behavior as well as a common contract.
5. Building one object’s behavior by having it contain or use other collaborating objects.
6. Broad interfaces force implementers to provide irrelevant members and make the contract harder to maintain.

## Challenge: notification channel

Create an `IMessageChannel` interface with `Send(message)`. Implement a console channel and a memory channel. Create an `AlertService` that depends on the interface and sends a low-stock alert. Demonstrate both implementations without changing the service.

### Sample solution

```vb
Option Strict On

Public Interface IMessageChannel
    Sub Send(message As String)
End Interface

Public Class ConsoleChannel
    Implements IMessageChannel
    Public Sub Send(message As String) Implements IMessageChannel.Send
        Console.WriteLine(message)
    End Sub
End Class

Public Class MemoryChannel
    Implements IMessageChannel
    Public Property LastMessage As String
    Public Sub Send(message As String) Implements IMessageChannel.Send
        LastMessage = message
    End Sub
End Class

Public Class AlertService
    Private ReadOnly _channel As IMessageChannel
    Public Sub New(channel As IMessageChannel)
        If channel Is Nothing Then Throw New ArgumentNullException(NameOf(channel))
        _channel = channel
    End Sub
    Public Sub ReportLowStock(product As String, quantity As Integer)
        _channel.Send($"Low stock: {product} has {quantity} left.")
    End Sub
End Class

Module Program
    Sub Main()
        Dim consoleService As New AlertService(New ConsoleChannel())
        consoleService.ReportLowStock("Tea", 2)

        Dim memory As New MemoryChannel()
        Dim testService As New AlertService(memory)
        testService.ReportLowStock("Rice", 1)
        Console.WriteLine($"Captured: {memory.LastMessage}")
    End Sub
End Module
```

The service code is identical for both channels. A real test would assert the captured message rather than print it.

## Key takeaways

- Interfaces specify capabilities; abstract classes can also share implementation and state.
- Constructor injection makes dependencies explicit and replaceable.
- Composition combines collaborators and often avoids brittle inheritance.
- Focused contracts are easier to implement, test, and evolve.
- Introduce abstractions at real boundaries, not as ceremony for every class.

## References

- [Interfaces in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/interfaces/)
- [Implements keyword](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/implements-clause)
- [Abstract classes](https://learn.microsoft.com/dotnet/visual-basic/language-reference/modifiers/mustinherit)
- [Dependency injection in .NET](https://learn.microsoft.com/dotnet/core/extensions/dependency-injection)
