# Chapter 007: Data Types, Type Inference, and Nullable Values

Every value has a type. A type tells the compiler what kind of value is stored, what operations are meaningful, and how much storage or precision is needed. Choosing types carefully prevents mistakes such as adding a name to a date or losing cents in a calculation.

## Learning goals

You will learn common VB.NET types, numeric ranges and precision, `Boolean`, `Char`, `String`, inference, `Nothing`, nullable value types, and how to choose a suitable type for a task.

## 1. Why types matter

Compare a text value and a number:

```vb
Dim ageText As String = "21"
Dim age As Integer = 21
```

Both display similar characters, but they behave differently. `age + 1` adds one. `ageText & "1"` joins characters and produces `"211"`. The type communicates intent and lets the compiler prevent invalid operations.

The compiler also checks assignments. With `Option Strict On`, assigning a decimal value directly to an integer is rejected because a fractional part could be lost. Choosing a type is therefore part of program design, not decoration.

## 2. Common built-in types

- `Boolean` stores `True` or `False`, such as `isRegistered`.
- `Byte` stores a small nonnegative integer; `Integer` is the usual general-purpose whole-number type; `Long` holds larger whole numbers.
- `Single` and `Double` store floating-point approximations, useful for scientific measurements where a tiny rounding difference is acceptable.
- `Decimal` stores base-10 decimal values with high precision and is commonly preferred for money.
- `Char` stores one UTF-16 code unit; `String` stores text.
- `Date` (an alias for `System.DateTime`) stores a date and time.
- `Object` can hold values of many types, but it loses useful compile-time information. Prefer a specific type when known.

Examples:

```vb
Dim isAvailable As Boolean = True
Dim attempts As Integer = 3
Dim distanceKm As Double = 12.75
Dim price As Decimal = 19.95D
Dim grade As Char = "A"c
Dim title As String = "VB.NET Basics"
Dim createdAt As Date = #12/1/2026 9:30:00 AM#
```

Suffixes can make a literal’s type explicit: `D` for `Decimal`, `L` for `Long`, `F` for `Single`, and `R` for `Double`; a trailing `c` marks a character literal. In real applications, prefer date parsing from a known format or a date constructor rather than ambiguous date literals. The sample literal uses Visual Basic date-literal syntax and can be interpreted according to the language’s date literal rules.

## 3. Whole numbers and ranges

`Integer` is a signed 32-bit integer, which is enough for many counters, indexes, and quantities. `Long` is a signed 64-bit integer and is useful for larger counts. `Byte` ranges from 0 to 255. A value outside a type’s range may overflow when checked arithmetic is enabled or wrap in some unchecked contexts. Do not select `Byte` merely because a number is small today; choose based on meaning and expected range.

```vb
Dim pageNumber As Integer = 1
Dim totalBytes As Long = 5_000_000_000L
Dim channelValue As Byte = 255
```

Underscores inside numeric literals can improve readability. They do not change the value. Avoid choosing a type based only on the current sample. For a database ID, first understand the schema and API contract.

## 4. Decimal versus floating-point values

Binary floating-point types such as `Double` can represent a vast range efficiently, but many decimal fractions have no exact binary representation. For example, a calculation such as `0.1 + 0.2` may produce a nearby value rather than exactly `0.3`. This is expected behavior, not a bug in the processor.

For currency-like calculations, `Decimal` is generally a better default:

```vb
Dim productPrice As Decimal = 0.1D
Dim tax As Decimal = 0.2D
Dim total As Decimal = productPrice + tax
Console.WriteLine(total) ' displays 0.3
```

`Decimal` still has finite precision and range; choose a rounding policy for real billing rules. For measurements and scientific work, `Double` is often appropriate, and comparisons may need a tolerance rather than exact equality. Do not mix numeric types casually; explicit conversions make precision choices visible.

## 5. Strings, characters, and Boolean logic

A `Char` holds one UTF-16 code unit, written as a quoted character followed by `c`:

```vb
Dim initial As Char = "M"c
```

A `String` can be empty or contain many characters, including Unicode text:

```vb
Dim greeting As String = "नमस्ते"
Dim emptyMessage As String = String.Empty
```

A string is not a mutable array of characters. Operations such as `Replace` produce a new string. This is important when you expect a method to change the original value.

`Boolean` represents truth. Conditions, comparisons, and logical operators produce Boolean values:

```vb
Dim isAdult As Boolean = age >= 18
Dim hasTicket As Boolean = True
Dim mayEnter As Boolean = isAdult AndAlso hasTicket
```

`AndAlso` and `OrElse` short-circuit: the right side is evaluated only if needed. This can avoid errors, for example checking that an object is not `Nothing` before reading a property. The operators chapter explores this in detail.

## 6. `Nothing` and nullable values

`Nothing` represents the default value of a type. For reference types such as `String`, it means “no object reference.” For a non-nullable value type such as `Integer`, `Nothing` means that type’s default value—in this case zero—not “no integer.” This distinction surprises many beginners:

```vb
Dim missingName As String = Nothing
Dim count As Integer = Nothing ' count becomes 0
```

When a value type needs to represent either a value or “not supplied,” declare it nullable using `?`:

```vb
Dim optionalAge As Integer? = Nothing
optionalAge = 24
```

Before using a nullable value as a regular integer, check whether it has a value. `HasValue` and `Value` are available, and `GetValueOrDefault` can provide a fallback:

```vb
If optionalAge.HasValue Then
    Console.WriteLine(optionalAge.Value)
Else
    Console.WriteLine("Age was not provided")
End If
```

You can also compare a nullable value with `Nothing` or use a fallback expression. Avoid reading `.Value` before confirming `HasValue`, because it throws an exception when empty. Nullable types are useful for optional form fields, database columns, and partial data imports.

## 7. Type inference and explicit types

With `Option Infer On`, `Dim` can infer the variable type from its initializer:

```vb
Dim city = "Kochi"           ' String
Dim itemCount = 4             ' Integer
Dim exchangeRate = 83.25R      ' Double
```

Inference does not make VB dynamically typed. Once inferred, the variable has a type. You cannot later assign an unrelated value without a conversion. Explicit declaration may make intent more visible:

```vb
Dim totalPrice As Decimal = 42.5D
```

Use inference when the right side clearly conveys the type. Add an explicit type when it improves readability, defines an API boundary, or avoids a misleading inferred type. `Option Infer` is a project setting; use the project’s established setting consistently.

## 8. Complete example: optional profile details

```vb
Option Strict On

Module Program
    Sub Main()
        Dim displayName As String = "Leena"
        Dim birthYear As Integer? = Nothing
        Dim yearsOfExperience As Integer = 2
        Dim isVerified As Boolean = False

        Console.WriteLine($"Name: {displayName}")
        Console.WriteLine($"Verified: {isVerified}")
        Console.WriteLine($"Experience: {yearsOfExperience} years")

        If birthYear.HasValue Then
            Console.WriteLine($"Birth year: {birthYear.Value}")
        Else
            Console.WriteLine("Birth year: not shared")
        End If
    End Sub
End Module
```

The optional birth year uses `Integer?` because zero would not mean “not supplied.” A value type with no nullable marker always has a concrete value.

## Exercises

1. Choose a type for: a product description, whether a light is on, a count of unread messages, and a price with cents.
2. Why might `Decimal` be preferable to `Double` for a receipt total?
3. What is the difference between `Dim count As Integer = Nothing` and `Dim count As Integer? = Nothing`?
4. Declare an optional `Date` named `middleName`? Correct the type choice and explain why.
5. A temperature measurement can be fractional and may be negative. Suggest a type and explain your choice.

### Exercise answers

1. `String`, `Boolean`, `Integer` (or `Long` if the domain can exceed its range), and `Decimal` respectively.
2. Decimal arithmetic represents many base-10 fractions more naturally and avoids typical binary floating-point artifacts in money calculations. Production systems still need explicit rounding rules.
3. The first creates an `Integer` whose default value is zero. The second creates a nullable integer with no value (`HasValue = False`).
4. `middleName` is text, so use `Dim middleName As String = Nothing` or an empty string by project convention. A date is not appropriate for a name.
5. `Double` is a common choice for scientific or physical measurements. If exact decimal steps are a business requirement, consider `Decimal`. Document units and acceptable precision.

## Challenge: product data card

Create a product summary with a name, SKU, price, available quantity, active status, and optional expiration date. Print every field. When expiration is missing, print “No expiration date”; otherwise print the date. Use appropriate types and initialize all fields.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Dim name As String = "Herbal tea"
        Dim sku As String = "HT-204"
        Dim price As Decimal = 6.75D
        Dim availableQuantity As Integer = 18
        Dim isActive As Boolean = True
        Dim expiresOn As Date? = Nothing

        Console.WriteLine($"{name} ({sku})")
        Console.WriteLine($"Price: {price:C}")
        Console.WriteLine($"Quantity: {availableQuantity}")
        Console.WriteLine($"Active: {isActive}")
        If expiresOn.HasValue Then
            Console.WriteLine($"Expires: {expiresOn.Value:d}")
        Else
            Console.WriteLine("No expiration date")
        End If
    End Sub
End Module
```

A real application should define its currency, date, and SKU validation rules. This exercise focuses on matching meaning to types.

## Key takeaways

- Types describe values and guide which operations and assignments are valid.
- Use `Integer` for ordinary whole-number counts, `Double` for many measurements, and `Decimal` for many financial calculations.
- A non-nullable value type always has a default value; `Nothing` on `Integer` means zero.
- Use `Nullable(Of T)` or `T?` when a value type can truly be absent.
- Type inference still produces a statically typed variable.
- Make precision, range, units, and absence explicit in your design.

## References

- [Visual Basic data types](https://learn.microsoft.com/dotnet/visual-basic/language-reference/data-types/)
- [Nullable value types](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/data-types/nullable-value-types)
- [Local type inference](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/variables/local-type-inference)
- [Decimal data type](https://learn.microsoft.com/dotnet/visual-basic/language-reference/data-types/decimal-data-type)
