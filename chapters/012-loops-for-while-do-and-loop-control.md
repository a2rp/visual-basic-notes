# Chapter 012: Loops with For, While, and Do

A loop repeats work. Instead of writing the same statement many times, describe what should repeat and when it should stop. The right loop makes the stopping condition clear and prevents accidental infinite repetition.

## Learning goals

You will use `For...Next` for a known count, `For Each` to visit items, `While` and `Do` for condition-controlled repetition, and `Exit` carefully. You will also recognize off-by-one errors and design a loop that always makes progress.

## 1. `For...Next` for a counted repetition

Use `For` when you know the first and last counter values:

```vb
For number As Integer = 1 To 5
    Console.WriteLine(number)
Next
```

The loop runs with `number` equal to 1, 2, 3, 4, and 5. The end value is included. The loop variable is a counter that the language advances after each iteration. Specify a step when counting by another amount:

```vb
For number As Integer = 0 To 10 Step 2
    Console.WriteLine(number) ' 0, 2, 4, 6, 8, 10
Next
```

A negative step counts downward:

```vb
For countdown As Integer = 3 To 1 Step -1
    Console.WriteLine(countdown)
Next
Console.WriteLine("Go!")
```

If the step direction can never reach the end condition, the loop may not run as intended. Make start, end, and step values agree.

## 2. Accumulating totals

A common pattern initializes a total before the loop and updates it each iteration:

```vb
Dim total As Integer = 0
For value As Integer = 1 To 4
    total += value
Next
Console.WriteLine(total) ' 10
```

The running total is `1`, then `3`, then `6`, then `10`. Initialize accumulators to the correct identity value: zero for addition, one for multiplication. For minimum or maximum, initialize from the first item or use a nullable value rather than guessing a magic starting number.

An off-by-one error happens when the loop repeats one time too many or too few. Decide whether your range is inclusive and test small boundaries like a start equal to end.

## 3. `For Each` to visit each item

When you need every item in a collection, use `For Each`:

```vb
Dim colors As String() = {"blue", "green", "gold"}
For Each color As String In colors
    Console.WriteLine(color)
Next
```

This focuses on the items, not their indexes. It is usually clearer than indexing when the position is irrelevant. If you need the index, use a `For` loop from zero to `Length - 1` and ensure the collection is not empty, or keep an explicit counter.

Avoid changing a collection’s structure while enumerating it with `For Each`; many collection types throw an exception if items are added or removed during enumeration. Build a separate result collection when filtering or transforming.

## 4. `While` for condition-controlled repetition

A `While` loop checks its condition before each iteration. It may run zero times:

```vb
Dim number As Integer = 1
While number <= 3
    Console.WriteLine(number)
    number += 1
End While
```

The condition must eventually become false. If `number += 1` is missing, the loop can continue forever. A useful mental check is: “Which statement moves the program closer to stopping?”

## 5. `Do` loops and validation

A `Do While` loop also checks before executing. `Do Until` repeats until a condition becomes true:

```vb
Dim attempts As Integer = 0
Do Until attempts = 3
    attempts += 1
    Console.WriteLine($"Attempt {attempts}")
Loop
```

A post-test loop checks after executing, so the body runs at least once:

```vb
Dim answer As String
Do
    Console.Write("Type YES to continue: ")
    answer = Console.ReadLine()
Loop Until String.Equals(answer, "YES", StringComparison.OrdinalIgnoreCase)
```

Use a post-test loop when one prompt or action must happen before the condition can be evaluated. Consider end-of-input and cancellation so that validation does not trap the user forever.

## 6. `Exit` and `Continue`

`Exit For`, `Exit While`, or `Exit Do` ends the current loop early. `Continue For`, `Continue While`, or `Continue Do` skips to the next iteration. These controls can be useful but can make flow harder to see when overused.

```vb
For number As Integer = 1 To 10
    If number = 5 Then Continue For
    Console.WriteLine(number)
Next
```

This skips printing 5. `Exit For` might be appropriate when a search finds its answer. Prefer a clear loop condition where possible, instead of scattered exits and continues.

## 7. Nested loops

A loop may contain another loop. The inner loop completes for each outer iteration:

```vb
For row As Integer = 1 To 3
    For column As Integer = 1 To 2
        Console.WriteLine($"row {row}, column {column}")
    Next
Next
```

This prints six combinations. If the outer loop has `m` iterations and the inner loop has `n`, the body runs `m * n` times. Nested loops are useful for grids and tables, but large nested loops can be slow; chapter 038 discusses performance.

## 8. Common loop mistakes

- **Never changes condition:** a `While` condition remains true forever. Update the controlling state or use a counted `For` loop.
- **Wrong inclusive bound:** arrays start at index zero, so the last valid index is `Length - 1`. A loop to `Length` tries one index too far.
- **Wrong step sign:** a descending loop needs a negative step.
- **Accumulator reset inside the loop:** initialize before the loop unless you intentionally reset for each item.
- **Empty data assumption:** handle collections with zero items before using their first element.
- **Integer overflow:** a counter at the type maximum cannot safely be incremented forever. Define reasonable bounds.

## Complete example: average of fixed scores

```vb
Option Strict On

Module Program
    Sub Main()
        Dim scores As Integer() = {80, 92, 75, 88}
        Dim total As Integer = 0

        For Each score As Integer In scores
            total += score
        Next

        If scores.Length = 0 Then
            Console.WriteLine("No scores available.")
            Return
        End If

        Dim average As Double = CDbl(total) / scores.Length
        Console.WriteLine($"Average: {average:F1}")
    End Sub
End Module
```

The empty-array check occurs after the sum because summing zero items is safe; it must happen before dividing by the count. `CDbl` makes the conversion to floating point explicit so that the average can have a fractional part.

## Exercises

1. Write a `For` loop that prints multiples of 3 from 3 through 18.
2. What causes an infinite loop in `While count < 5` if `count` starts at 0?
3. When is `For Each` clearer than an index-based `For` loop?
4. How many times does the body run in `For i As Integer = 2 To 6`?
5. A list has 4 rows and 3 columns. How many times does the innermost body of a nested loop run?
6. Why check a collection’s count before dividing by it?

### Exercise answers

1. `For value As Integer = 3 To 18 Step 3` then print `value`, ending with `Next`.
2. The loop body must increment or otherwise change `count`; without progress it remains 0 and the condition remains true.
3. When you need each item’s value but do not need its index; `For Each` expresses that intention directly.
4. Five times: 2, 3, 4, 5, and 6.
5. Twelve times, because `4 * 3 = 12`.
6. Dividing by zero is invalid, and an average over no values is undefined. Report the empty case rather than returning a misleading number.

## Challenge: number guessing with limited attempts

Choose a fixed secret number. Give the user at most five attempts. Parse each guess safely, tell them whether it is too high or low, and stop early when correct. At the end, report success or reveal the answer.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Const Secret As Integer = 17
        Const MaxAttempts As Integer = 5
        Dim solved As Boolean = False

        For attempt As Integer = 1 To MaxAttempts
            Console.Write($"Attempt {attempt}/{MaxAttempts}: ")
            Dim guess As Integer
            If Not Integer.TryParse(Console.ReadLine(), guess) Then
                Console.WriteLine("Please enter a whole number.")
                Continue For
            End If

            If guess = Secret Then
                solved = True
                Exit For
            ElseIf guess < Secret Then
                Console.WriteLine("Too low.")
            Else
                Console.WriteLine("Too high.")
            End If
        Next

        If solved Then
            Console.WriteLine("Correct!")
        Else
            Console.WriteLine($"No attempts left. The number was {Secret}.")
        End If
    End Sub
End Module
```

A malformed guess consumes an attempt in this version. You could instead repeat the prompt until a valid integer is entered, but be careful to keep the attempt count behavior understandable.

## Key takeaways

- Use `For` for a known count and `For Each` to visit all collection items.
- Use `While` or `Do` when repetition depends on a changing condition.
- Check loop bounds, progress, step direction, and empty collections.
- `Exit` and `Continue` change loop flow; use them intentionally.
- Test a loop with a small range and reason about exactly how many iterations occur.

## References

- [For...Next statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/for-next-statement)
- [For Each...Next statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/for-each-next-statement)
- [While...End While statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/while-end-while-statement)
- [Do...Loop statement](https://learn.microsoft.com/dotnet/visual-basic/language-reference/statements/do-loop-statement)
