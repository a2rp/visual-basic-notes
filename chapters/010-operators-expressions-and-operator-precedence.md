# Chapter 010: Operators, Expressions, and Precedence

An operator combines values or changes a value. Expressions use operators to calculate results, compare data, and make decisions. Understanding the operator rules prevents subtle mistakes such as integer division where a fraction was expected or a condition that groups differently than intended.

## Learning goals

You will use arithmetic, comparison, logical, concatenation, and assignment operators; understand precedence; use short-circuit logic safely; and make expressions easier to read with parentheses.

## 1. Arithmetic operators

The common arithmetic operators are:

| Operator | Meaning | Example |
|---|---|---|
| `+` | add | `4 + 3` gives `7` |
| `-` | subtract | `9 - 5` gives `4` |
| `*` | multiply | `6 * 2` gives `12` |
| `/` | division | `7 / 2` gives `3.5` |
| `\` | integer division | `7 \ 2` gives `3` |
| `Mod` | remainder | `7 Mod 2` gives `1` |
| `^` | exponentiation | `2 ^ 3` gives `8` |

The types of operands affect the result. `/` performs division that can include a fractional result. `\` discards the fractional quotient as an integer division operation. Use `Mod` for remainder questions such as whether an integer is even:

```vb
Dim isEven As Boolean = number Mod 2 = 0
```

Do not assume `Mod` is a universal test for any mathematical divisibility when values may be floating-point approximations. For whole-number cases it is straightforward.

## 2. Assignment and compound assignment

Assignment stores a result in a variable:

```vb
Dim total As Integer = 10
total = total + 4
```

Compound assignment combines an operation with assignment:

```vb
total += 4
total -= 2
total *= 3
```

This shorthand should not hide side effects. For a simple local number it is clear; with a property or complex expression, prefer a form that makes evaluation obvious. Assignment is not a comparison. In VB, `=` can assign in a statement and compare inside a Boolean expression, depending on context.

## 3. Comparison operators

Comparisons produce a `Boolean` value:

```vb
Dim isPassing As Boolean = score >= 60
Dim isNotEmpty As Boolean = name <> ""
Dim sameCount As Boolean = firstCount = secondCount
```

Operators include `=`, `<>`, `<`, `>`, `<=`, and `>=`. For strings, comparison behavior may depend on the operation and culture. For identifiers or protocol tokens, explicitly choose an ordinal comparison when appropriate. This matters in security-sensitive code: a culture-sensitive comparison can have surprising results for certain characters.

To check whether an object reference is `Nothing`, use `Is Nothing`:

```vb
If customer Is Nothing Then
    Console.WriteLine("No customer selected")
End If
```

For value equality on custom objects, learn the type’s equality behavior instead of assuming `=` always means “same contents.”

## 4. Logical operators and short circuiting

Use `AndAlso` and `OrElse` for everyday Boolean logic:

- `a AndAlso b` is false as soon as `a` is false; `b` is evaluated only if needed.
- `a OrElse b` is true as soon as `a` is true; `b` is evaluated only if needed.

```vb
If input IsNot Nothing AndAlso input.Length > 0 Then
    Console.WriteLine(input)
End If
```

Without short-circuiting, accessing `.Length` on `Nothing` would fail. `And` and `Or` are also logical operators, but they evaluate both sides for Boolean operands. VB also supports bitwise operations with integral values. Choose the operator whose evaluation and meaning you intend; `AndAlso`/`OrElse` are usually the clearest for conditions.

`Not` negates a Boolean condition:

```vb
If Not isReady Then
    Console.WriteLine("Wait")
End If
```

Use parentheses when combining several conditions, even where the precedence is known:

```vb
If (isMember OrElse hasCoupon) AndAlso orderTotal >= 25D Then
    Console.WriteLine("Discount applies")
End If
```

The parentheses show that either eligibility condition must be true and the minimum total must also be met.

## 5. Concatenation and interpolation

The ampersand `&` joins strings:

```vb
Dim fullName As String = firstName & " " & lastName
```

VB also permits `+` for string concatenation in some contexts, but `&` communicates concatenation more clearly and avoids confusing text joining with numeric addition. Prefer interpolation for messages:

```vb
Dim summary As String = $"{itemCount} items cost {total:C}."
```

Do not rely on implicit conversions to turn arbitrary objects into strings. Call a suitable formatting method or use interpolation with a well-defined format.

## 6. Operator precedence

Operators do not all run in a simple left-to-right order. Multiplication and division generally happen before addition and subtraction; parentheses can change grouping:

```vb
Dim resultA As Integer = 2 + 3 * 4       ' 14
Dim resultB As Integer = (2 + 3) * 4     ' 20
```

Comparisons are evaluated after arithmetic expressions. Logical operations combine the resulting Boolean values. When readability matters, add parentheses rather than asking a reader to remember a long precedence table:

```vb
Dim eligible As Boolean = (age >= 18) AndAlso (hasPermission OrElse isAdministrator)
```

Exponentiation and unary operators also have language-defined precedence. If a calculation is not obvious, write the intended grouping with parentheses and, where helpful, break it into named intermediate variables.

## 7. Integer division and numeric edge cases

The type of a calculation can affect its result. For example, integer division intentionally discards a fractional quotient:

```vb
Dim averageWhole As Integer = 10 \ 3 ' 3
Dim averageExact As Decimal = 10D / 3D ' decimal approximation
```

Division by zero is an error for integer and decimal operations. Floating-point division can produce infinity or NaN in some cases instead of throwing. Validate denominators when they come from user input. Overflow can also occur when a result exceeds the range of its type. Select types deliberately and test boundary values.

## 8. Complete example: eligibility rule

```vb
Option Strict On

Module Program
    Sub Main()
        Dim isMember As Boolean = True
        Dim hasCoupon As Boolean = False
        Dim orderTotal As Decimal = 32D
        Dim minimumForOffer As Decimal = 25D

        Dim hasDiscount As Boolean =
            (isMember OrElse hasCoupon) AndAlso
            orderTotal >= minimumForOffer

        If hasDiscount Then
            Console.WriteLine("The order qualifies for the offer.")
        Else
            Console.WriteLine("The order does not qualify yet.")
        End If
    End Sub
End Module
```

The result is true because the customer is a member and the order exceeds the minimum. Parentheses make the rule visible and easier to change.

## Exercises

1. What is the result of `2 + 3 * 4`? How can you make the addition happen first?
2. What does `17 Mod 5` return? Give one practical use for `Mod`.
3. Why is `AndAlso` safer than `And` in `value IsNot Nothing AndAlso value.Length > 0`?
4. Write a Boolean expression for “age is at least 18 and has permission.”
5. Which operator is clearer for joining `firstName` and `lastName`: `+` or `&`? Why?
6. What is the difference between `/` and `\` for `7` divided by `2`?

### Exercise answers

1. It is `14` because multiplication happens before addition. `(2 + 3) * 4` produces `20`.
2. `2`; `Mod` can determine if a whole number is even by checking if `number Mod 2 = 0`.
3. If the left side is false, `AndAlso` skips the right side, so it does not access `.Length` on a missing object. `And` evaluates both sides.
4. `(age >= 18) AndAlso hasPermission`.
5. `&`, because it clearly means string concatenation rather than numeric addition.
6. `/` can return a fractional result such as `3.5`; `\` performs integer division and returns `3`.

## Challenge: shipping calculator

Write a program that determines whether shipping is free. Free shipping applies when the customer is a member or the order total is at least 75. Also, an order must have at least one item. Use short-circuit logic and print the computed shipping charge: zero when free, otherwise 8.50.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Dim isMember As Boolean = False
        Dim itemCount As Integer = 2
        Dim orderTotal As Decimal = 52D
        Dim qualifiesByAccountOrTotal As Boolean =
            isMember OrElse orderTotal >= 75D
        Dim freeShipping As Boolean =
            itemCount > 0 AndAlso qualifiesByAccountOrTotal

        Dim shippingCharge As Decimal = If(freeShipping, 0D, 8.5D)
        Console.WriteLine($"Free shipping: {freeShipping}")
        Console.WriteLine($"Shipping charge: {shippingCharge:C}")
    End Sub
End Module
```

The `If` operator here chooses between two values. With the sample values, shipping costs 8.50. In a user-facing program, validate item count and total before evaluating the rule.

## Key takeaways

- Arithmetic, comparison, logical, and assignment operators have distinct roles.
- Use `AndAlso` and `OrElse` when conditions should short-circuit.
- `Mod` returns a remainder; `\` is integer division; `/` supports fractional results.
- Parentheses and named intermediate results make intent explicit.
- Use `&` or interpolation for strings and validate values such as divisors.

## References

- [Visual Basic operators](https://learn.microsoft.com/dotnet/visual-basic/language-reference/operators/)
- [Operator precedence](https://learn.microsoft.com/dotnet/visual-basic/language-reference/operators/operator-precedence)
- [Logical and bitwise operators](https://learn.microsoft.com/dotnet/visual-basic/language-reference/operators/logical-and-bitwise-operators)
