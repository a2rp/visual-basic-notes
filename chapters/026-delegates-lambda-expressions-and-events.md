# Chapter 026: Delegates, Lambda Expressions, and Events

Sometimes a procedure needs another procedure as an input, or an object needs to notify other parts of a program that something happened. Delegates represent references to methods. Lambda expressions provide short inline functions. Events provide a publish-and-subscribe pattern built on delegates.

## Learning goals

You will understand delegate types, use `Action` and `Func`, write lambda expressions, declare and raise events, subscribe and unsubscribe handlers, and avoid common lifetime and event-design problems.

## 1. A delegate describes a method shape

A delegate type specifies the parameter and return types of compatible methods:

```vb
Public Delegate Function PriceRule(price As Decimal) As Decimal

Function AddTax(price As Decimal) As Decimal
    Return price * 1.08D
End Function

Dim rule As PriceRule = AddressOf AddTax
Dim total As Decimal = rule(100D)
```

`AddressOf` creates a method reference compatible with the delegate. Calling `rule(100D)` invokes the referenced function. The method needs matching parameter and return types. Delegates can refer to instance methods as well as shared methods.

You will often use built-in generic delegates instead of declaring a custom type:

- `Action(Of T)` represents a method that accepts `T` and returns no value.
- `Func(Of T, TResult)` accepts `T` and returns `TResult`.
- `Predicate(Of T)` accepts `T` and returns `Boolean`.

```vb
Dim printName As Action(Of String) = AddressOf Console.WriteLine
Dim isLongName As Predicate(Of String) = Function(name) name.Length > 8
Dim doubled As Func(Of Integer, Integer) = Function(value) value * 2
```

These delegate types are used by callbacks, collection operations, and events.

## 2. Lambda expressions

A lambda is an inline procedure or function. A single expression is concise:

```vb
Dim square As Func(Of Integer, Integer) = Function(number) number * number
```

A multi-line lambda can include statements and a return:

```vb
Dim describe As Func(Of Integer, String) =
    Function(score)
        If score >= 60 Then Return "Pass"
        Return "Retry"
    End Function
```

The compiler often infers parameter types from the expected delegate. Add explicit types when it helps understanding. Keep lambdas short; move complicated logic to a named method so it can be tested and explained independently.

## 3. Pass behavior as an argument

A callback lets a method customize part of its behavior:

```vb
Sub ProcessNames(names As IEnumerable(Of String), action As Action(Of String))
    For Each name As String In names
        action(name)
    Next
End Sub
```

Call with a method group or lambda:

```vb
ProcessNames(names, AddressOf Console.WriteLine)
ProcessNames(names, Sub(name) Console.WriteLine(name.ToUpperInvariant()))
```

This pattern is common in events, collection operations, and UI callbacks. A callback may run later than expected, so think about captured variables and object lifetimes.

## 4. Closures capture variables

A lambda can use a variable from its surrounding scope. This is a closure:

```vb
Dim minimum As Integer = 10
Dim isLarge As Predicate(Of Integer) = Function(value) value >= minimum
```

The lambda reads `minimum` when it runs. If the captured variable changes before execution, the lambda may observe the new value. This is useful, but can surprise you in loops or delayed callbacks. Keep captured state immutable where possible and avoid capturing a short-lived object in a callback that outlives it.

## 5. Events publish that something happened

An event lets subscribers register handlers. The publisher does not need to know who listens:

```vb
Public Class TimerDemo
    Public Event Tick As EventHandler

    Public Sub Trigger()
        RaiseEvent Tick(Me, EventArgs.Empty)
    End Sub
End Class
```

Subscribe with `AddHandler` and unsubscribe with `RemoveHandler`:

```vb
Dim timer As New TimerDemo()
AddHandler timer.Tick, AddressOf OnTick
timer.Trigger()
RemoveHandler timer.Tick, AddressOf OnTick
```

The event handler is a method with a compatible signature:

```vb
Sub OnTick(sender As Object, e As EventArgs)
    Console.WriteLine("Tick received")
End Sub
```

In a class or form, put the handler as a member procedure. UI designers may generate `Handles button.Click`; `AddHandler` is useful for dynamic subscriptions.

## 6. Event arguments and publisher identity

The common .NET event pattern uses `EventHandler` or `EventHandler(Of TEventArgs)`. Custom event arguments derive from `EventArgs` and carry event information:

```vb
Public Class ProgressEventArgs
    Inherits EventArgs
    Public ReadOnly Property Percent As Integer

    Public Sub New(percent As Integer)
        Me.Percent = percent
    End Sub
End Class
```

Declare `Public Event ProgressChanged As EventHandler(Of ProgressEventArgs)` and raise it with the sender and event data. The sender identifies the publisher; event arguments describe what changed. Keep event data immutable when possible so subscribers see a consistent snapshot.

## 7. Unsubscribe and avoid retention problems

An event publisher holds references to its handlers. If a long-lived publisher retains a short-lived subscriber, that subscriber may stay in memory longer than intended. Remove handlers when the subscription is no longer needed. Anonymous lambdas are difficult to unsubscribe unless you save the delegate instance:

```vb
Dim handler As EventHandler = Sub(sender, e) Console.WriteLine("Changed")
AddHandler source.Changed, handler
RemoveHandler source.Changed, handler
```

Do not raise events while an object is in a partially updated state. Subscribers may call back into the publisher. Update internal state first, then notify when the object is consistent.

Ordinary .NET events invoke handlers synchronously on the thread that raises the event. A slow handler can therefore slow the publisher, and an exception from a handler may interrupt later work. UI applications also have thread-affinity rules: a background worker should marshal updates to the UI thread rather than directly changing a control. Use asynchronous event patterns only when the framework supports them, and make cancellation and error behavior explicit. These details matter in responsive desktop apps.

## 8. Complete example: temperature alert

```vb
Option Strict On

Public Class TemperatureChangedEventArgs
    Inherits EventArgs
    Public ReadOnly Property Celsius As Decimal
    Public Sub New(celsius As Decimal)
        Me.Celsius = celsius
    End Sub
End Class

Public Class Thermometer
    Public Event TemperatureChanged As EventHandler(Of TemperatureChangedEventArgs)

    Public Sub SetTemperature(celsius As Decimal)
        RaiseEvent TemperatureChanged(Me, New TemperatureChangedEventArgs(celsius))
    End Sub
End Class

Module Program
    Sub Main()
        Dim thermometer As New Thermometer()
        AddHandler thermometer.TemperatureChanged, AddressOf OnTemperatureChanged
        thermometer.SetTemperature(31D)
        RemoveHandler thermometer.TemperatureChanged, AddressOf OnTemperatureChanged
    End Sub

    Private Sub OnTemperatureChanged(sender As Object, e As TemperatureChangedEventArgs)
        If e.Celsius >= 30D Then
            Console.WriteLine($"Warning: {e.Celsius:F1} C is hot.")
        Else
            Console.WriteLine($"Temperature: {e.Celsius:F1} C")
        End If
    End Sub
End Module
```

For brevity this raises an event on every call. A real sensor might raise only when a value changes and should validate the sensor range.

## Exercises

1. What does a delegate type describe?
2. Which built-in delegate represents a function from `Integer` to `String`?
3. What does `AddressOf` do?
4. How does a VB publisher raise an event?
5. Why should a handler sometimes be removed?
6. What is a closure?

### Exercise answers

1. The parameter and return shape of compatible methods.
2. `Func(Of Integer, String)`.
3. It creates a method reference compatible with a delegate or event handler.
4. With `RaiseEvent EventName(sender, eventArgs)` inside the declaring type.
5. A long-lived publisher can keep a subscriber referenced; removing the handler ends the subscription and can prevent unwanted retention or callbacks.
6. A lambda that captures variables from its surrounding scope.

## Challenge: stock alert event

Create a `StockItem` with a quantity and a `LowStock` event. When quantity is set below five, raise the event with the current quantity. Subscribe in `Main`, print the alert, then unsubscribe.

### Sample solution

```vb
Option Strict On

Public Class StockEventArgs
    Inherits EventArgs
    Public ReadOnly Property Quantity As Integer
    Public Sub New(quantity As Integer)
        Me.Quantity = quantity
    End Sub
End Class

Public Class StockItem
    Public Event LowStock As EventHandler(Of StockEventArgs)
    Private _quantity As Integer

    Public Property Quantity As Integer
        Get
            Return _quantity
        End Get
        Set(value As Integer)
            If value < 0 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            _quantity = value
            If _quantity < 5 Then RaiseEvent LowStock(Me, New StockEventArgs(_quantity))
        End Set
    End Property
End Class

Module Program
    Sub Main()
        Dim item As New StockItem()
        AddHandler item.LowStock, AddressOf OnLowStock
        item.Quantity = 3
        RemoveHandler item.LowStock, AddressOf OnLowStock
    End Sub

    Private Sub OnLowStock(sender As Object, e As StockEventArgs)
        Console.WriteLine($"Restock soon; only {e.Quantity} remain.")
    End Sub
End Module
```

If quantity is repeatedly assigned below five, this raises repeatedly. A production design might raise only when crossing from five or more to fewer than five; define event semantics carefully.

## Key takeaways

- Delegates describe callable method shapes; `Action` and `Func` cover common cases.
- Lambdas provide inline behavior, and closures capture surrounding variables.
- Events publish changes without requiring knowledge of subscribers.
- Use `EventHandler(Of TEventArgs)` for the common .NET event pattern.
- Unsubscribe when a subscription ends and raise events only after state is consistent.

## References

- [Delegates in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/delegates/)
- [Lambda expressions](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/lambda-expressions)
- [Events](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/events/)
- [EventHandler(Of TEventArgs)](https://learn.microsoft.com/dotnet/api/system.eventhandler-1)
