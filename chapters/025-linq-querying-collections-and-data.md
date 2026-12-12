# Chapter 025: LINQ—Querying Collections and Data

LINQ (Language Integrated Query) gives .NET developers a consistent way to filter, transform, sort, group, and aggregate data. You can use it with arrays, lists, database providers, XML, and other queryable sources. This chapter begins with in-memory collections and explains the difference between query syntax and method syntax.

## Learning goals

You will use `Where`, `Select`, `OrderBy`, `GroupBy`, and aggregate methods; write a LINQ query; understand deferred execution; and choose when to materialize results or use a loop instead.

## 1. Start with a typed collection

Suppose a program has products:

```vb
Public Class Product
    Public Property Name As String
    Public Property Category As String
    Public Property Price As Decimal
End Class

Dim products As New List(Of Product) From {
    New Product With {.Name = "Tea", .Category = "Drinks", .Price = 4.5D},
    New Product With {.Name = "Coffee", .Category = "Drinks", .Price = 8D},
    New Product With {.Name = "Rice", .Category = "Food", .Price = 30D}
}
```

LINQ works over sequences. Add `Imports System.Linq` if the project does not include common imports automatically. LINQ operators generally return a sequence, so operations can be combined into a pipeline.

## 2. Filter with `Where`

`Where` keeps items that satisfy a condition:

```vb
Dim affordable = products.Where(Function(product) product.Price < 10D)
```

The lambda expression `Function(product) ...` provides the condition for each element. The variable name `product` represents one item as LINQ visits the sequence. The query has not necessarily run yet; many LINQ operators use deferred execution.

You can continue with another operation:

```vb
For Each product In affordable
    Console.WriteLine(product.Name)
Next
```

The iteration enumerates the query and evaluates the filter. The original list is not changed.

## 3. Transform values with `Select`

`Select` maps each item to a new value:

```vb
Dim labels = products.Select(Function(product) $"{product.Name}: {product.Price:C}")
```

This result is a sequence of strings, not products. Use `Select` to project only the fields needed or create a new shape:

```vb
Dim summaries = products.Select(Function(product) New With {
    .product.Name,
    .product.Price
})
```

Anonymous types are useful for local projections. For public APIs or longer-lived domain objects, define a named type instead. A common mistake is to expect `Select` to update the original collection; it creates a new projected sequence.

## 4. Sort and combine operations

`OrderBy` sorts ascending, and `OrderByDescending` sorts descending. `ThenBy` adds a secondary sort key:

```vb
Dim sorted = products _
    .Where(Function(product) product.Price > 0D) _
    .OrderBy(Function(product) product.Category) _
    .ThenBy(Function(product) product.Name)
```

The sequence is sorted when enumerated or materialized. For text ordering, default comparer behavior may not match the current user’s language or desired case handling. Choose a comparer when requirements call for a specific rule.

Pipelines should be readable. Break a long chain across lines and use intermediate query variables when a stage deserves a name. Avoid deeply nested lambdas that obscure the data flow.

## 5. Query syntax and method syntax

VB also supports query syntax, which resembles SQL:

```vb
Dim affordable =
    From product In products
    Where product.Price < 10D
    Order By product.Name
    Select product
```

This is translated into method calls behind the scenes. Query syntax can read naturally for filters, ordering, joins, and grouping. Method syntax is common for operations such as `Count`, `Any`, and `Sum`, and both styles can be combined. Choose the style that makes the transformation easiest to understand.

## 6. Aggregate and test a sequence

Common terminal methods summarize or test a sequence:

```vb
Dim productCount As Integer = products.Count()
Dim hasExpensiveItem As Boolean = products.Any(Function(p) p.Price > 20D)
Dim totalPrice As Decimal = products.Sum(Function(p) p.Price)
Dim cheapest As Product = products.OrderBy(Function(p) p.Price).FirstOrDefault()
```

`Any` is often preferable to `Count() > 0` when you only need to know whether a matching item exists, because it can stop after the first match. `First` throws if there is no item; `FirstOrDefault` returns the default value, often `Nothing` for a reference type. Check the result before accessing it.

Other operators include `Single`/`SingleOrDefault`, which express that at most one match is expected, and `Min`/`Max`, which summarize values. Choose the method that reflects the data contract. Do not use `Single` just because you expect one item unless duplicates should genuinely be treated as an error.

## 7. Deferred execution and materialization

Many LINQ queries are deferred: they run when the results are enumerated. If the source collection changes before enumeration, the query may observe the changed contents. If you need a snapshot, call `ToList()` or `ToArray()`:

```vb
Dim currentAffordable As List(Of Product) =
    products.Where(Function(p) p.Price < 10D).ToList()
```

Materialization uses memory and executes the query now. Do not call `ToList()` after every LINQ operator; that creates unnecessary copies. Materialize when you need stable results, repeated enumeration over an expensive query, or a mutable list for a later operation.

Some sources can only be enumerated once, or may represent database work. Think about when and where evaluation happens. LINQ to Objects runs operations in memory; LINQ providers such as Entity Framework may translate expressions into another language like SQL, with provider-specific limitations.

## 8. Grouping

`GroupBy` collects elements by a key:

```vb
Dim byCategory = From product In products
                 Group By product.Category Into CategoryProducts = Group

For Each group In byCategory
    Console.WriteLine(group.Category)
    For Each product In group.CategoryProducts
        Console.WriteLine($"  {product.Name}")
    Next
Next
```

Grouping can make a query easier than manually managing a dictionary of lists. Be aware that it stores groups and may consume memory. For large data, understand whether the provider performs grouping remotely or in memory.

## 9. Loops versus LINQ

LINQ is concise for clear transformations, but a loop can be easier to debug when there are multiple side effects or complex branching. Avoid putting logging, mutation, or network calls inside a query lambda. Query expressions should describe what values to select; use an explicit loop for actions.

Do not enumerate the same deferred query repeatedly if its source is expensive or mutable. If performance matters, measure the complete operation and inspect allocations. Readability remains a key design factor.

## Complete example: available product report

```vb
Option Strict On
Imports System.Linq

Module Program
    Sub Main()
        Dim prices As Decimal() = {12D, 4.5D, 30D, 8D}
        Dim affordable = From price In prices
                         Where price < 15D
                         Order By price
                         Select price

        For Each price As Decimal In affordable
            Console.WriteLine($"{price:C}")
        Next

        Console.WriteLine($"Affordable count: {affordable.Count()}")
        Console.WriteLine($"Has item under $5: {affordable.Any(Function(p) p < 5D)}")
    End Sub
End Module
```

The `Count` and `Any` calls enumerate the deferred query again. For an array, the work is small. If the source were expensive or could change, materialize once and query the result.

## Exercises

1. Which operator filters a sequence: `Where` or `Select`?
2. What does `Select` do to each element?
3. When does a deferred LINQ query usually execute?
4. Which method asks whether at least one item matches a condition?
5. Why might `FirstOrDefault` need a `Nothing` check?
6. When should you use a loop rather than a LINQ pipeline?

### Exercise answers

1. `Where`.
2. It projects each element to a new value or shape.
3. When it is enumerated or a terminal operation forces evaluation.
4. `Any(predicate)`.
5. If no item exists, a reference-type result is generally `Nothing`.
6. When the operation has complex branching or side effects, or when a loop is clearer and easier to debug.

## Challenge: grade summary

Given a sequence of scores, filter passing scores, sort them, calculate the count and average, and print each passing value. Handle the case with no passing scores without dividing by zero.

### Sample solution

```vb
Option Strict On
Imports System.Linq

Module Program
    Sub Main()
        Dim scores As Integer() = {45, 82, 67, 91, 38}
        Dim passing As List(Of Integer) = scores _
            .Where(Function(score) score >= 50) _
            .OrderBy(Function(score) score) _
            .ToList()

        If passing.Count = 0 Then
            Console.WriteLine("No passing scores.")
            Return
        End If

        For Each score As Integer In passing
            Console.WriteLine(score)
        Next

        Dim average As Double = passing.Average()
        Console.WriteLine($"Passing count: {passing.Count}")
        Console.WriteLine($"Passing average: {average:F1}")
    End Sub
End Module
```

The query is materialized once because the result is displayed and summarized more than once. For arbitrary user scores, validate the allowed range before running the query.

## Key takeaways

- `Where` filters, `Select` projects, and ordering operators sort sequences.
- Query syntax and method syntax are both LINQ and can be combined.
- Terminal methods such as `Any`, `Count`, and `Sum` execute the query.
- Deferred queries may see changes to their source; materialize when a stable snapshot is needed.
- Use loops for complex side effects and keep query transformations focused.

## References

- [LINQ in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/concepts/linq/)
- [Standard query operators](https://learn.microsoft.com/dotnet/csharp/linq/standard-query-operators/)
- [Deferred execution](https://learn.microsoft.com/dotnet/standard/linq/deferred-execution-lazy-evaluation)
- [Enumerable class](https://learn.microsoft.com/dotnet/api/system.linq.enumerable)
