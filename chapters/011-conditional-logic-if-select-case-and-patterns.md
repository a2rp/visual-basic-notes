# Chapter 011: Conditional Logic with If and Select Case

Programs often need to choose what to do based on data: accept or reject a form, calculate a discount, or show a message for a menu option. Conditional statements let the program follow different paths. Good conditions express the rule clearly and account for boundary values.

## Learning goals

You will write multiline `If...Then...Else`, combine conditions safely, use `Select Case` for alternatives, compare ranges, check `Nothing`, and test boundary cases.

## 1. A simple `If` statement

The basic form executes a block when a Boolean condition is true:

```vb
If temperature > 30 Then
    Console.WriteLine("It is a hot day.")
End If
```

When the condition is false, the body is skipped. Use `Else` for a second path:

```vb
If balance >= purchasePrice Then
    Console.WriteLine("Purchase can proceed.")
Else
    Console.WriteLine("Not enough balance.")
End If
```

Use `ElseIf` when there are several mutually exclusive conditions:

```vb
If score >= 90 Then
    Console.WriteLine("A")
ElseIf score >= 80 Then
    Console.WriteLine("B")
ElseIf score >= 70 Then
    Console.WriteLine("C")
Else
    Console.WriteLine("Keep practicing")
End If
```

Order matters. A score of 95 also satisfies `score >= 80`, so the most specific or highest threshold should come first. Conditions are checked from top to bottom; the first true branch runs, and remaining branches are skipped.

## 2. Single-line conditionals and the `If` operator

VB supports a single-line `If` statement:

```vb
If isReady Then Console.WriteLine("Go")
```

It is useful for a very small action, but multiline form is more readable for branches, nested logic, or maintenance. Do not confuse the `If` statement with the `If` operator, which chooses and returns a value:

```vb
Dim accessLabel As String = If(isAdministrator, "Admin", "Standard")
```

The two-argument form is the null-coalescing form: `If(value, fallback)` returns the first argument when it is not `Nothing`, otherwise it returns the fallback. VB evaluates only the selected branch of the three-argument conditional form. This can avoid evaluating an expression that is not needed.

```vb
Dim displayName As String = If(userName, "Guest")
Dim label As String = If(score >= 60, "Pass", "Retry")
```

Choose a normal `If` statement when each branch performs multiple actions; choose the operator when a value is being selected.

## 3. Combine Boolean conditions

Use `AndAlso` when all conditions must be true and `OrElse` when any condition can be true:

```vb
If age >= 18 AndAlso hasPermission Then
    Console.WriteLine("Access granted")
End If

If isWeekend OrElse isPublicHoliday Then
    Console.WriteLine("Office is closed")
End If
```

Short-circuiting is important. `AndAlso` skips the right side if the left side is false; `OrElse` skips the right side if the left side is true. This allows safe checks such as:

```vb
If customer IsNot Nothing AndAlso customer.IsActive Then
    Console.WriteLine("Active customer")
End If
```

Use parentheses to show the intended grouping:

```vb
If (isMember OrElse hasCoupon) AndAlso orderTotal >= 50D Then
    Console.WriteLine("Offer applies")
End If
```

Avoid deeply nested conditions. Extract a meaningful Boolean variable or helper function when a rule becomes difficult to explain in one sentence.

## 4. Nested conditions and guard clauses

A condition can contain another condition, but nesting makes it harder to follow:

```vb
If isSignedIn Then
    If hasPermission Then
        Console.WriteLine("Welcome")
    End If
End If
```

When the unsuccessful case should stop a procedure, a guard clause can reduce nesting:

```vb
If Not isSignedIn Then
    Console.WriteLine("Sign in first.")
    Return
End If

If Not hasPermission Then
    Console.WriteLine("You do not have access.")
    Return
End If

Console.WriteLine("Welcome")
```

A guard clause exits early when a precondition is not met. Use it when it makes the normal path easier to see; do not use `Return` to hide a complex process with many unexpected exits.

## 5. `Select Case` for multiple alternatives

When one expression is compared against several values, `Select Case` can be clearer than a long `ElseIf` chain:

```vb
Select Case menuChoice
    Case "N"
        Console.WriteLine("Create a new record")
    Case "L"
        Console.WriteLine("List records")
    Case "Q", "X"
        Console.WriteLine("Quit selected")
    Case Else
        Console.WriteLine("Unknown choice")
End Select
```

Multiple values in one `Case` share the same action. `Case Else` handles all values not covered by earlier cases. Include it when an unexpected value needs a clear response.

You can use ranges:

```vb
Select Case score
    Case 90 To 100
        Console.WriteLine("Excellent")
    Case 70 To 89
        Console.WriteLine("Good")
    Case 0 To 69
        Console.WriteLine("Keep learning")
    Case Else
        Console.WriteLine("Score is outside 0-100")
End Select
```

Order the ranges so they do not overlap and consider invalid values explicitly. `Select Case` also supports relational clauses such as `Case Is < 0`. Consult the language reference for the full syntax when rules are complex.

## 6. Type and object checks

VB can check an object’s runtime type using `TypeOf ... Is`:

```vb
If TypeOf value Is String Then
    Console.WriteLine("The value is text")
End If
```

This is useful when an API genuinely provides values of different runtime types. In normal application design, prefer a specific type or a shared interface over repeatedly inspecting types. For nullable values, test `HasValue` before `.Value`, or use a safe fallback. For object references, use `Is Nothing` rather than comparing a reference to a value with `=`.

## 7. Make boundary cases explicit

For a rule such as “free delivery applies to orders of at least 50,” test 49.99, 50, and 50.01. Those values reveal whether the boundary is inclusive. Also test empty input, the minimum and maximum, values just outside the range, and combinations where one condition is true but another is false.

Write the rule in plain language before translating it into a condition. For example:

> A learner passes if their score is at least 50 and they submitted the assignment.

```vb
Dim passed As Boolean = score >= 50 AndAlso submittedAssignment
```

That sentence makes the `AndAlso` relationship clear. If the actual policy is “score at least 50 or an approved exception,” express and name the exception explicitly.

## Complete example: shipping options

```vb
Option Strict On

Module Program
    Sub Main()
        Dim orderTotal As Decimal = 68D
        Dim isMember As Boolean = False
        Dim shippingMethod As String = "standard"
        Dim shippingCost As Decimal

        If orderTotal >= 75D OrElse isMember Then
            shippingCost = 0D
        Else
            Select Case shippingMethod.ToLowerInvariant()
                Case "standard"
                    shippingCost = 6D
                Case "express"
                    shippingCost = 14D
                Case Else
                    Console.WriteLine("Unknown shipping method.")
                    Return
            End Select
        End If

        Console.WriteLine($"Shipping: {shippingCost:C}")
    End Sub
End Module
```

The order gets free shipping when the total is high enough or the customer is a member. Otherwise the selected method determines the charge. A real system should validate user-entered text and use a defined set of shipping options instead of accepting arbitrary strings.

## Exercises

1. Write an `If...Else` that prints “Even” or “Odd” based on `number Mod 2`.
2. Why should the `score >= 90` branch come before `score >= 80` in a grading chain?
3. Write a condition for a discount that requires membership and an order total of at least 100.
4. Rewrite a menu with values `A`, `B`, and all others using `Select Case`.
5. A nullable integer named `selectedYear` may be empty. How do you safely decide whether to print its value?
6. For a rule `age >= 18`, list three useful test values near the boundary.

### Exercise answers

1. `If number Mod 2 = 0 Then` print “Even”, otherwise print “Odd”.
2. A score of 95 also satisfies 80. The first true branch wins, so the highest threshold must be checked first.
3. `(isMember) AndAlso (orderTotal >= 100D)`. Parentheses are optional here but make the rule easy to read.
4. Use `Select Case choice`, `Case "A"`, `Case "B"`, and `Case Else`, followed by `End Select`.
5. Check `If selectedYear.HasValue Then` before printing `selectedYear.Value`; otherwise print a message indicating it was not selected.
6. 17, 18, and 19. These check just below, at, and just above the cutoff.

## Challenge: membership eligibility

Create a rule for a library membership discount. A customer qualifies when they are a member and either their order total is at least 40 or they use an approved coupon. Print the qualifying reason, or say no discount applies. Test all combinations mentally before running.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Dim isMember As Boolean = True
        Dim orderTotal As Decimal = 25D
        Dim hasApprovedCoupon As Boolean = True
        Dim qualifies As Boolean = isMember AndAlso
                                  (orderTotal >= 40D OrElse hasApprovedCoupon)

        If Not isMember Then
            Console.WriteLine("Membership is required for this discount.")
        ElseIf qualifies Then
            If orderTotal >= 40D Then
                Console.WriteLine("Discount applies: member minimum reached.")
            Else
                Console.WriteLine("Discount applies: approved coupon accepted.")
            End If
        Else
            Console.WriteLine("No discount applies.")
        End If
    End Sub
End Module
```

The nested `If` explains which path qualified. A production program should represent coupon approval through trusted validation, not accept a user’s unchecked claim.

## Key takeaways

- `If...ElseIf...Else` is best for ordered rules; `Select Case` is clear for many alternatives of one expression.
- Use `AndAlso` and `OrElse` to express conditions and short-circuit safely.
- A three-argument `If` operator chooses a value; the statement executes actions.
- Guard clauses and named Boolean variables can reduce nesting.
- Test just below, at, and just above each important boundary.

## References

- [If...Then...Else statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/if-then-else-statement)
- [Select...Case statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/select-case-statement)
- [If operator](https://learn.microsoft.com/dotnet/visual-basic/language-reference/operators/if-operator)
