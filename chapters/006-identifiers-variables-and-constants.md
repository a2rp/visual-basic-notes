# Chapter 006: Identifiers, Variables, and Constants

Programs work with named pieces of information. A variable gives a value a useful name and a place to be stored while the program runs. A constant names a value that should not change. Choosing clear names and the right declaration style makes a program easier to understand, test, and modify.

## Learning goals

After this chapter, you can create legal identifiers, declare and initialize local variables, update values, choose constants, understand scope at a basic level, and avoid common naming and assignment mistakes.

## 1. Names are labels for meaning

An identifier is a name used for a variable, constant, procedure, class, property, or other program element. Compare these declarations:

```vb
Dim x As Decimal = 19.99D
Dim monthlySubscriptionPrice As Decimal = 19.99D
```

Both are valid, but the second name tells a reader what the value represents. A good name answers questions such as “count of what?”, “price for which thing?”, and “is this a status or a quantity?” Prefer `orderCount`, `unitPrice`, and `isArchived` over vague names such as `x`, `data`, or `flag`.

VB identifiers may contain letters, digits, and underscores. They cannot start with a digit and cannot contain spaces. Examples:

```vb
Dim student2Name As String = "Noor" ' valid
Dim _temporaryTotal As Decimal = 12D ' valid, though a leading underscore is often avoided
' Dim 2students As Integer = 2 ' invalid: begins with a digit
' Dim student name As String = "Noor" ' invalid: contains a space
```

VB is case-insensitive, so `score`, `Score`, and `SCORE` refer to the same identifier. Do not try to create separate variables by changing capitalization. Follow one naming style consistently. Common conventions are PascalCase for public types and members (`InvoiceTotal`) and camelCase for local variables and parameters (`invoiceTotal`). The most important rule is clarity and consistency with the project.

## 2. Declaring and initializing variables

Use `Dim` to declare a local variable. State its type with `As`, and optionally give it an initial value:

```vb
Dim customerName As String
Dim itemCount As Integer = 3
Dim unitPrice As Decimal = 4.25D
```

A declaration reserves a name and type. Initialization supplies the first value. Initializing close to the declaration helps readers see the value before it is used. You may assign a value later:

```vb
Dim attemptsRemaining As Integer = 3
attemptsRemaining = attemptsRemaining - 1
Console.WriteLine(attemptsRemaining) ' 2
```

The equals sign in a VB assignment means “store the value on the right into the variable on the left.” It does not describe mathematical equality. The expression uses the old value of `attemptsRemaining`, subtracts one, then stores the result back into the same variable. Compound assignment is a shorter equivalent:

```vb
attemptsRemaining -= 1
```

Other common compound assignments include `+=`, `*=`, and `/=`. Use them only when the shorter form remains easy to read.

With `Option Strict On`, the compiler requires safe, explicit conversions in many situations. A variable’s declared type is not a suggestion: assigning a `String` to an `Integer` without parsing or conversion should be rejected. This strictness catches errors before the program runs.

## 3. Inferred types with `Option Infer`

VB can infer a local variable’s type from its initializer when type inference is enabled (the standard SDK templates enable it):

```vb
Dim city = "Jaipur"       ' inferred as String
Dim quantity = 5           ' inferred as Integer
Dim taxRate = 0.18D        ' inferred as Decimal
```

Inference is convenient when the type is obvious. An explicit type can be clearer when a value’s intended representation is not obvious or when changing the initializer should not silently change the variable’s type:

```vb
Dim accountBalance As Decimal = 1250D
```

Avoid declarations without an initializer when inference is expected, because there is no value from which to infer a useful type. For beginners, explicit `As` declarations are a good way to learn the type system. As you gain experience, mix explicit declarations and inference based on clarity.

## 4. Constants for values that do not change

A constant is declared with `Const`. Its value must be known at compile time and cannot be reassigned later:

```vb
Const SalesTaxRate As Decimal = 0.08D
Const MaximumLoginAttempts As Integer = 5
```

Then use the name instead of repeating a “magic number” throughout the program:

```vb
Dim subtotal As Decimal = 50D
Dim tax As Decimal = subtotal * SalesTaxRate
Dim total As Decimal = subtotal + tax
```

If the tax rate changes, one declaration is easy to update. A constant is appropriate for fixed rules or stable values, such as the number of days in a week. A value that may vary while the program runs—such as a user’s current score—must be a variable. Environment-specific values such as file paths are often better stored in configuration rather than hard-coded constants.

VB also has `ReadOnly` fields and properties. Unlike `Const`, a `ReadOnly` value can be assigned at runtime, commonly in a constructor, and then cannot be changed through ordinary assignment. That distinction matters for values loaded from configuration or computed when an object is created. The class chapters revisit this pattern.

## 5. Assignment is not comparison

The `=` symbol has more than one role. In an assignment, it stores a result:

```vb
Dim points As Integer = 10
points = points + 5
```

In a condition, it compares values and produces `True` or `False`:

```vb
If points = 15 Then
    Console.WriteLine("Exactly fifteen")
End If
```

Read the surrounding syntax to determine which role is intended. Other comparisons include `<>` (not equal), `<`, `>`, `<=`, and `>=`.

A frequent beginner mistake is to use `=` when the intent is to update a value but accidentally reverse the sides, or to assume a variable declaration automatically updates later. Check that the left side of an assignment is something that can receive a value, and the right side computes the new value.

## 6. Scope and lifetime at a glance

A local variable declared inside a procedure is normally available only from its declaration to the end of that procedure or containing block:

```vb
Sub PrintTotal()
    Dim total As Decimal = 12D
    Console.WriteLine(total)
End Sub
```

Code outside `PrintTotal` cannot refer to this local `total`. This limited scope is helpful: fewer parts of a program can accidentally change the value. A variable declared inside a branch or loop may have a narrower block scope depending on the construct and compiler rules; keep declarations close to their use and avoid relying on subtle scope behavior.

Class-level fields are discussed later. They represent state that can live as long as an object, so they have different lifetime and design implications. Do not make a value global simply because it is convenient. Pass information as a parameter when a procedure needs it; this makes dependencies visible and helps testing.

## 7. Complete example: simple receipt

```vb
Option Strict On

Module Program
    Sub Main()
        Const DiscountRate As Decimal = 0.10D
        Dim productName As String = "Notebook"
        Dim quantity As Integer = 3
        Dim unitPrice As Decimal = 2.50D

        Dim subtotal As Decimal = quantity * unitPrice
        Dim discount As Decimal = subtotal * DiscountRate
        Dim finalTotal As Decimal = subtotal - discount

        Console.WriteLine($"Product: {productName}")
        Console.WriteLine($"Quantity: {quantity}")
        Console.WriteLine($"Subtotal: {subtotal:C}")
        Console.WriteLine($"Discount: {discount:C}")
        Console.WriteLine($"Total: {finalTotal:C}")
    End Sub
End Module
```

`DiscountRate` is a constant because this example’s rule is fixed. `quantity`, `unitPrice`, and the calculated amounts are variables. Currency formatting uses the current culture, so the currency symbol and separators may vary by computer settings.

## Exercises

1. Write declarations for a learner’s name (`String`), completed lesson count (`Integer`), and completion percentage (`Double`). Give each an initial value.
2. Declare a variable `walletBalance` as `Decimal` with 40 dollars, then subtract 7.50 dollars.
3. Which should be a constant in a program: the current user name, a fixed number of hours in one day, or a score that changes after each question? Explain.
4. Fix the invalid names: `3rdPlace`, `first name`, `total-cost`. Suggest a legal, readable alternative for each.
5. In the receipt program, if quantity becomes 4 and other values stay the same, calculate the subtotal, discount, and total.

### Exercise answers

1. Example: `Dim learnerName As String = "Sam"`, `Dim lessonsCompleted As Integer = 4`, `Dim completionPercent As Double = 40.0`.
2. `Dim walletBalance As Decimal = 40D` then `walletBalance -= 7.50D`. The new balance is 32.50.
3. The fixed hours-in-a-day value is a constant. The username depends on who is logged in, and a score changes as the program runs, so those are variables.
4. Use `thirdPlace`, `firstName`, and `totalCost`. Identifiers cannot start with a digit or contain spaces/hyphens.
5. Subtotal is `4 * 2.50 = 10.00`; discount is `10.00 * 0.10 = 1.00`; total is `9.00`.

## Challenge: savings goal

Create a console program that declares a savings goal, current savings, and a monthly contribution. Calculate how many full months are needed to reach the goal. For this challenge, use a loop and print the savings after each month. The loop is previewed here and covered fully in Chapter 012.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Const SavingsGoal As Decimal = 500D
        Dim balance As Decimal = 125D
        Dim monthlyContribution As Decimal = 75D
        Dim months As Integer = 0

        While balance < SavingsGoal
            months += 1
            balance += monthlyContribution
            Console.WriteLine($"Month {months}: {balance:C}")
        End While

        Console.WriteLine($"Goal reached in {months} months.")
    End Sub
End Module
```

The program reports five months: 200, 275, 350, 425, then 500. If the contribution could be zero or negative, validate it before entering the loop; otherwise the loop might never reach the goal.

## Key takeaways

- Use meaningful identifiers and consistent naming; VB names ignore capitalization differences.
- `Dim` declares a variable; an initializer gives it a starting value.
- Assignment stores a computed value; comparison checks whether values are equal.
- `Const` is for compile-time values that never change; changing program state belongs in a variable.
- Keep local variables close to their use and prefer narrow scope.
- Use `Decimal` for many financial calculations and make conversions explicit.

## References

- [Visual Basic local type inference](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/variables/local-type-inference)
- [Visual Basic constants](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/constants-enums/constants)
- [Visual Basic naming conventions](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/program-structure/naming-conventions)
