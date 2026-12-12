# Chapter 015: Subs, Functions, Parameters, and Return Values

Procedures let you name a task and reuse it. A `Sub` performs an action and does not return a value; a `Function` calculates and returns a value. Parameters let callers provide the information a procedure needs. Small, well-named procedures make a program easier to understand and test.

## Learning goals

You will declare and call a `Sub` and a `Function`, pass arguments, return values, understand `ByVal` and `ByRef`, use typed parameters, and design procedures that do one clear job.

## 1. A procedure keeps code together

A `Sub` procedure groups statements that perform an action:

```vb
Sub PrintWelcome()
    Console.WriteLine("Welcome to the course!")
End Sub
```

Call it by name:

```vb
PrintWelcome()
```

The parentheses show a procedure call with no arguments. `End Sub` closes the procedure block. A procedure can be declared inside a `Module` or a type such as a class. Its accessibility and location affect where it can be called; the class chapters explore that further.

## 2. Parameters and arguments

A parameter is a named input listed in a procedure declaration. An argument is the actual value supplied by the caller:

```vb
Sub PrintGreeting(name As String)
    Console.WriteLine($"Hello, {name}!")
End Sub

PrintGreeting("Aman")
```

`name` is the parameter; `"Aman"` is the argument. A procedure can have multiple typed parameters:

```vb
Sub PrintReceipt(itemName As String, quantity As Integer, unitPrice As Decimal)
    Dim total As Decimal = quantity * unitPrice
    Console.WriteLine($"{itemName}: {total:C}")
End Sub
```

Arguments are supplied in declaration order unless named arguments are used. Named arguments can make a call easier to read:

```vb
PrintReceipt(itemName:="Tea", quantity:=2, unitPrice:=3.25D)
```

Prefer a small number of parameters with clear meaning. If a procedure needs many related pieces of data, a class or structure may be a better model.

## 3. Return a value from a Function

A `Function` declares a return type and uses `Return` to send a result to its caller:

```vb
Function Add(first As Integer, second As Integer) As Integer
    Return first + second
End Function

Dim result As Integer = Add(4, 7)
```

Every normal path in a function must return a value of the declared type. A function can be used in an expression or assigned to a variable. Keep the return value predictable: a function named `CalculateTotal` should calculate and return a total, not also write to the console or silently edit unrelated state.

```vb
Function CalculateSubtotal(quantity As Integer, unitPrice As Decimal) As Decimal
    Return quantity * unitPrice
End Function
```

Return types are part of the procedure’s contract. Use a meaningful type rather than `Object`, and choose `Decimal` for calculations that require decimal monetary behavior.

## 4. ByVal and ByRef

VB parameters are `ByVal` by default. The procedure receives a copy of the argument value. For value types such as `Integer`, changes to the parameter do not change the caller’s variable:

```vb
Sub AddOne(ByVal number As Integer)
    number += 1
End Sub

Dim count As Integer = 5
AddOne(count)
' count is still 5
```

`ByRef` lets a procedure assign a new value to the caller’s variable:

```vb
Sub AddOneToCaller(ByRef number As Integer)
    number += 1
End Sub
```

Now the caller’s `count` becomes 6 after the call. `ByRef` is sometimes useful for output parameters or APIs, but it makes side effects less visible. Prefer returning a value when possible:

```vb
count = AddOneAndReturn(count)
```

For reference types, `ByVal` copies the object reference, not the entire object. The procedure can mutate the referenced object, but it cannot replace the caller’s variable with a different reference unless the parameter is `ByRef`. This distinction is important and is revisited with classes and collections.

## 5. Optional and named arguments preview

A parameter can have an optional default value, but optional arguments are most useful when the default is stable and unsurprising:

```vb
Sub PrintTitle(title As String, Optional prefix As String = "Note")
    Console.WriteLine($"{prefix}: {title}")
End Sub
```

Calls can omit `prefix` or name it. Chapter 016 covers optional parameters, overloads, and parameter arrays in more detail. Avoid defaults that change with current time, configuration, or mutable global state.

## 6. Procedure design: inputs, work, output

Before writing a procedure, describe its contract:

- What inputs does it require?
- What result does it return, if any?
- What assumptions or valid ranges apply?
- Does it perform a side effect such as writing a file or displaying text?

Separate calculation from interaction. A `Function CalculateTax` can return a number, while a `Sub PrintInvoice` can display it. This separation makes calculations testable without capturing console output.

Use names that begin with an action for procedures: `CalculateDiscount`, `ReadUserChoice`, `SaveSettings`. Keep one main responsibility per procedure. If a procedure is difficult to explain in a sentence, consider splitting it into smaller parts—but avoid creating tiny wrappers with no additional meaning.

## 7. Scope and visibility

A local procedure can call another procedure in the same module or type if it is accessible. A procedure declared as `Private` is limited to its containing type, while `Public` exposes it more broadly. For examples within one module, accessibility modifiers can be omitted; for reusable APIs, declare intended visibility deliberately.

A parameter and local variable are available within their procedure’s scope. Their lifetime normally ends when the call finishes. Returning a value is how a caller receives a computed result. Avoid storing temporary results in global variables, since that hides the data flow and makes calls harder to reason about.

## Complete example: convert temperature

```vb
Option Strict On

Module Program
    Function CelsiusToFahrenheit(celsius As Decimal) As Decimal
        Return celsius * 9D / 5D + 32D
    End Function

    Sub PrintTemperature(city As String, celsius As Decimal)
        Dim fahrenheit As Decimal = CelsiusToFahrenheit(celsius)
        Console.WriteLine($"{city}: {celsius:F1} C = {fahrenheit:F1} F")
    End Sub

    Sub Main()
        PrintTemperature("Delhi", 25D)
        PrintTemperature("Shimla", 8D)
    End Sub
End Module
```

The conversion function has no console side effect; `PrintTemperature` handles output. Decimal arithmetic makes the calculation’s numeric choice explicit. `F1` is a formatting specifier for display, not a change to the stored value.

## Exercises

1. Explain the difference between a `Sub` and a `Function`.
2. In `Function DoubleIt(value As Integer) As Integer`, identify the parameter and return type.
3. What happens to the caller’s integer when a `ByVal` parameter is incremented?
4. How can a procedure change the caller’s integer variable directly?
5. Write a function that accepts a price and tax rate as `Decimal` values and returns the price including tax.
6. Why is it helpful for a calculation function not to print its own result?

### Exercise answers

1. A `Sub` performs actions and has no return value; a `Function` returns a typed value with `Return`.
2. `value` is the parameter; `Integer` after `As` is the return type.
3. Nothing changes in the caller’s variable for a value type; the procedure changed its local copy.
4. Declare the parameter `ByRef`, though returning a result and assigning it at the call site is often clearer.
5. For example: `Function PriceWithTax(price As Decimal, rate As Decimal) As Decimal` followed by `Return price * (1D + rate)` and `End Function`.
6. It can be reused in a GUI, web app, or unit test without producing console output; input, calculation, and presentation remain separate.

## Challenge: reusable discount calculation

Write a function that takes a subtotal and discount rate, validates that the subtotal is nonnegative and rate is between 0 and 1, and returns the final total. Then call it for two purchases and print the results. Decide how invalid input should be signaled; this sample uses an argument exception.

### Sample solution

```vb
Option Strict On

Module Program
    Function CalculateFinalTotal(subtotal As Decimal, discountRate As Decimal) As Decimal
        If subtotal < 0D Then Throw New ArgumentOutOfRangeException(NameOf(subtotal))
        If discountRate < 0D OrElse discountRate > 1D Then
            Throw New ArgumentOutOfRangeException(NameOf(discountRate))
        End If
        Return subtotal * (1D - discountRate)
    End Function

    Sub Main()
        Dim firstTotal As Decimal = CalculateFinalTotal(80D, 0.10D)
        Dim secondTotal As Decimal = CalculateFinalTotal(25D, 0.05D)
        Console.WriteLine($"First purchase: {firstTotal:C}")
        Console.WriteLine($"Second purchase: {secondTotal:C}")
    End Sub
End Module
```

The function is reusable and keeps validation beside the calculation’s contract. A user-facing program should catch the exception at an appropriate boundary and show a helpful message; later chapters discuss exception handling.

## Key takeaways

- Use `Sub` for actions and `Function` for a typed result.
- Parameters describe inputs; arguments supply values at a call site.
- `ByVal` is the normal default; `ByRef` allows assignment back to the caller’s variable.
- Keep calculations separate from user interaction when practical.
- Make preconditions and return types explicit, and keep each procedure focused.

## References

- [Procedures in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/)
- [Sub procedures](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/sub-procedures)
- [Function procedures](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/function-procedures)
- [Passing arguments by value and by reference](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/procedures/passing-arguments-by-value-and-by-reference)
