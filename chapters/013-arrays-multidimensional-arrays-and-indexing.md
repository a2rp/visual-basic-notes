# Chapter 013: Arrays, Multidimensional Arrays, and Indexing

An array stores a fixed number of values of the same type. Arrays are useful for small groups of related data, such as scores or weekday names. They use zero-based indexes, so learning bounds and safe iteration is essential.

## Learning goals

You will declare and initialize arrays, read and update elements, find array bounds, iterate safely, use multidimensional arrays, and understand when a resizable collection is a better choice.

## 1. Create an array

A typed array declaration uses `()` after the element type:

```vb
Dim scores As Integer() = {88, 92, 75}
Dim names As String() = {"Asha", "Dev", "Ira"}
```

The initializer determines the length. An array’s length cannot be changed after creation; adding or removing values is usually easier with `List(Of T)`, covered in Chapter 024.

You can create an array of a specified length:

```vb
Dim temperatures(3) As Double
```

VB array bounds in this declaration are inclusive. It creates indexes 0, 1, 2, and 3—four elements. This syntax often surprises people coming from languages where a length of 3 means three items. Every element starts with its type’s default value: zero for numeric value types, `False` for `Boolean`, and `Nothing` for reference types. Set values before relying on them.

## 2. Indexes and bounds

Array indexes start at zero. For a three-item array, valid indexes are 0, 1, and 2. The final index is `Length - 1`:

```vb
Dim colors As String() = {"red", "green", "blue"}
Console.WriteLine(colors(0))
Console.WriteLine(colors(colors.Length - 1))
```

Attempting `colors(3)` throws `IndexOutOfRangeException`. Check the array length or use an iteration construct. If the array is empty, do not access element zero. `Length` gives the total count. `GetLowerBound(0)` and `GetUpperBound(0)` are available for less common arrays whose lower bounds differ from zero.

```vb
For index As Integer = 0 To colors.Length - 1
    Console.WriteLine($"{index}: {colors(index)}")
Next
```

If the array is empty, `Length - 1` is -1 and this loop runs zero times. This is safer than reading the first element before checking the length.

## 3. Read, update, and copy elements

Use the index to read or assign one element:

```vb
Dim scores As Integer() = {70, 80, 90}
scores(1) = 85
Console.WriteLine(scores(1))
```

An array variable holds a reference to an array object. Assigning one array variable to another does not copy every element:

```vb
Dim first As Integer() = {1, 2, 3}
Dim second As Integer() = first
second(0) = 99
' first(0) is also 99: both variables refer to the same array.
```

If you need an independent copy, use `Array.Copy` or `Clone` and understand whether it is shallow or deep when elements are objects.

## 4. Iterate and calculate

`For Each` visits each value without exposing its index:

```vb
Dim total As Integer = 0
For Each score As Integer In scores
    total += score
Next
```

Use an index-based loop when you need positions or must update elements. A loop that reads `values(index + 1)` must stop before the final element. Test collections of length zero, one, and two to reveal boundary errors.

An average should handle an empty array because there is no average for zero items:

```vb
If scores.Length = 0 Then
    Console.WriteLine("No scores.")
Else
    Dim average As Double = scores.Average()
End If
```

This uses a LINQ extension method. A manual sum-and-divide loop is also useful for learning. Either way, check for an empty collection before dividing by its count.

## 5. Array helpers

The `Array` class provides `Sort`, `Reverse`, `IndexOf`, and `Copy`:

```vb
Dim numbers As Integer() = {5, 2, 9}
Array.Sort(numbers)
Array.Reverse(numbers)
```

These methods mutate the array. If you need the original order, make a copy first. `Array.IndexOf` returns -1 when it cannot find an item, so check the result before using it as an index:

```vb
Dim position As Integer = Array.IndexOf(numbers, 5)
If position >= 0 Then
    Console.WriteLine($"Found at index {position}")
End If
```

For strings, decide whether search should be case-sensitive and culture-aware. Search rules should match the data’s meaning.

## 6. Multidimensional rectangular arrays

A rectangular two-dimensional array represents rows and columns:

```vb
Dim seats(1, 2) As String
seats(0, 0) = "A1"
seats(0, 1) = "A2"
seats(1, 0) = "B1"
```

This creates two rows and three columns because bounds are inclusive. Use `GetLength(dimension)` to obtain the number of elements along a dimension:

```vb
For row As Integer = 0 To seats.GetLength(0) - 1
    For column As Integer = 0 To seats.GetLength(1) - 1
        Console.WriteLine(seats(row, column))
    Next
Next
```

A rectangular array differs from a jagged array, which is an array whose elements are arrays. Jagged arrays can represent rows of different lengths. Validate each inner array before indexing it.

## 7. When to use arrays

Arrays fit data with a fixed number of elements and useful indexes. If you need to insert, remove, or grow a list, `List(Of T)` is usually more convenient. If each item has several named fields, use a class or structure instead of parallel arrays:

```vb
Dim productNames As String() = {"Tea", "Rice"}
Dim productPrices As Decimal() = {4D, 30D}
```

These arrays rely on matching indexes. A `Product` type becomes safer as the program grows. Keep simple stable data simple; introduce a richer model when relationships become difficult to maintain.

## Complete example: score summary

```vb
Option Strict On

Module Program
    Sub Main()
        Dim scores As Integer() = {82, 95, 74, 88}
        Dim total As Integer = 0
        Dim highest As Integer = scores(0)

        For index As Integer = 0 To scores.Length - 1
            total += scores(index)
            If scores(index) > highest Then highest = scores(index)
        Next

        Dim average As Double = CDbl(total) / scores.Length
        Console.WriteLine($"Count: {scores.Length}")
        Console.WriteLine($"Average: {average:F1}")
        Console.WriteLine($"Highest: {highest}")
    End Sub
End Module
```

This assumes the array is nonempty because it reads `scores(0)`. A reusable version must handle an empty array first.

## Exercises

1. For `Dim letters As Char() = {"a"c, "b"c, "c"c}`, what is the last valid index?
2. What does `Dim values(4) As Integer` create: four or five elements? List the indexes.
3. Write a loop that prints every value without using an index.
4. What does `Array.IndexOf` return when an item is missing, and why check it?
5. If two variables reference the same array, does an update through one affect the other?
6. When is `List(Of T)` more suitable than an array?

### Exercise answers

1. Index 2.
2. Five elements: indexes 0 through 4. VB uses an inclusive upper bound in this declaration.
3. `For Each value As Integer In values`, print `value`, then `Next`.
4. It returns -1. Using -1 as an array index is invalid, so check that the result is nonnegative.
5. Yes. Both references point to the same array object.
6. When the number of elements changes or convenient add/remove operations are needed.

## Challenge: weekly habit tracker

Create a two-dimensional Boolean array for seven days and two daily habits. Mark several cells `True`, print the grid, and count completed check-ins. Derive loop bounds from `GetLength`.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Dim done(6, 1) As Boolean
        done(0, 0) = True
        done(0, 1) = True
        done(1, 0) = True
        done(3, 1) = True

        Dim completed As Integer = 0
        For day As Integer = 0 To done.GetLength(0) - 1
            For habit As Integer = 0 To done.GetLength(1) - 1
                If done(day, habit) Then completed += 1
                Console.Write(If(done(day, habit), "Y ", "- "))
            Next
            Console.WriteLine()
        Next
        Console.WriteLine($"Completed check-ins: {completed}")
    End Sub
End Module
```

The first dimension has seven day indexes, 0–6. The second has two habit indexes, 0–1. A real tracker would likely use dates and named habit records instead of unexplained numeric positions.

## Key takeaways

- Arrays have fixed size and zero-based indexes; the last valid index is normally `Length - 1`.
- In VB, `Dim values(4)` allocates five positions because the bound is inclusive.
- Derive bounds from `Length` or `GetLength`, and handle empty arrays.
- Assigning an array variable copies its reference, not the elements.
- Use `For Each` when the index is irrelevant; use a list or domain type when the data grows or gains structure.

## References

- [Arrays in Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/arrays/)
- [Array class](https://learn.microsoft.com/dotnet/api/system.array)
- [How to declare an array](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/language-features/arrays/how-to-declare-an-array)
