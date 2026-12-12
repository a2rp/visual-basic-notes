# Chapter 024: Collections—Lists, Dictionaries, and Sets

Arrays have a fixed size. Collections provide behaviors such as adding, removing, and looking up values. The .NET generic collections keep element types explicit and prevent accidentally mixing unrelated data. This chapter focuses on `List(Of T)`, `Dictionary(Of TKey, TValue)`, and `HashSet(Of T)`.

## Learning goals

You will select a collection for a task, add and remove items, look up values by key, avoid duplicate set entries, iterate safely, and understand equality and basic performance tradeoffs.

## 1. `List(Of T)` for an ordered sequence

A list stores items in order and can grow or shrink:

```vb
Dim tasks As New List(Of String) From {"Read", "Practice"}
tasks.Add("Review")
tasks.Insert(1, "Take notes")
tasks.Remove("Read")
```

`Count` gives the number of items, while `Capacity` describes allocated storage. Use `Count` for bounds and length checks. A list can be indexed from zero like an array:

```vb
For index As Integer = 0 To tasks.Count - 1
    Console.WriteLine($"{index + 1}. {tasks(index)}")
Next
```

Use `For Each` when you only need the values. Do not add or remove elements while enumerating with `For Each`; many collection enumerators detect modification and throw. Build a new list or collect items to remove first.

## 2. Search, sort, and remove

`Contains` checks whether a value is present. `IndexOf` returns its index or -1. `Remove` deletes the first matching item and returns whether it found one:

```vb
If tasks.Contains("Review") Then
    Console.WriteLine("Review is scheduled.")
End If

Dim removed As Boolean = tasks.Remove("Review")
```

Searching a list generally examines items one by one, so it takes time proportional to the number of entries. Sorting changes list order:

```vb
tasks.Sort(StringComparer.OrdinalIgnoreCase)
```

Choose a comparer that matches the user or system requirements. A list fits when order matters and common operations are iteration or appending. If frequent lookup by a unique identifier is the main task, a dictionary may be a better choice.

## 3. `Dictionary(Of TKey, TValue)` for key-based lookup

A dictionary maps a key to one value. Keys must be unique:

```vb
Dim countryCodes As New Dictionary(Of String, String) From {
    {"IN", "India"},
    {"JP", "Japan"}
}
```

Use `TryGetValue` to safely look up a key:

```vb
Dim countryName As String
If countryCodes.TryGetValue("IN", countryName) Then
    Console.WriteLine(countryName)
Else
    Console.WriteLine("Unknown code")
End If
```

Indexing with `countryCodes("IN")` reads a value, but indexing a missing key throws `KeyNotFoundException`. Assigning by a new key adds it; assigning an existing key replaces its value. Use `Add` when a duplicate key should be treated as a mistake.

Dictionary keys rely on equality and hashing. For string identifiers, supply an appropriate comparer, such as `StringComparer.OrdinalIgnoreCase`, if case-insensitive keys are intended. Avoid changing an object’s hash-related fields while it is used as a key.

## 4. `HashSet(Of T)` for unique values

A set stores unique values and is useful for membership checks or removing duplicates:

```vb
Dim tags As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
tags.Add("dotnet")
tags.Add("VB")
Dim addedAgain As Boolean = tags.Add("DOTNET")
```

`addedAgain` is `False` because the comparer treats the spelling as an existing value. Sets do not promise insertion order for display. Use a list if order matters. `Add` returns `False` when an equal item already exists. Set operations include `UnionWith`, `IntersectWith`, and `ExceptWith`.

## 5. Equality determines duplicates

For primitive values and strings, default equality is often intuitive. For custom classes, decide whether equality means “same object” or “same identifying data.” A dictionary or set uses equality and hashing to decide whether keys or items are the same. If a custom type is a key, implement equality and hash code consistently or use an immutable key type with suitable equality semantics.

Do not use mutable display names as keys if they can change. Prefer a stable identifier, such as a numeric ID or immutable code. A key must continue to locate the entry after insertion.

## 6. Choose the right structure

- Use an array for a fixed number of indexed values.
- Use `List(Of T)` for an ordered sequence that grows or shrinks.
- Use `Dictionary(Of TKey, TValue)` for lookup by unique key.
- Use `HashSet(Of T)` for uniqueness and membership checks.

These are defaults, not strict rules. A sorted dictionary, queue, stack, linked list, or immutable collection may fit a specialized requirement. Consider the operations you need most often and whether order matters. Do not choose a collection only from a benchmark headline; workload, data size, and key behavior matter.

A queue follows first-in, first-out order: the first item added is the first removed. It is useful for work waiting to be processed. A stack follows last-in, first-out order: the most recently added item is removed first, which fits undo histories and nested operations. Both express intent more clearly than using a list and manually maintaining indexes. A linked list supports efficient insertions when you already have a node, but locating an arbitrary item remains linear. Choose a collection based on the operations you need, not on assumptions that one structure is always fastest.

For small lists, a linear search is usually simple and fast enough. A dictionary gives average constant-time key lookups, but it uses extra memory and requires stable key equality. If a collection is shared across threads, the ordinary `List`, `Dictionary`, and `HashSet` types do not automatically make concurrent changes safe. Use appropriate synchronization or concurrent collection types when multiple threads update shared state.

## 7. Avoid leaking mutable collection state

If a class returns its internal `List(Of T)` directly, callers can change it without going through the class’s rules. Expose a read-only view, copy the data, or provide methods that control changes. A read-only interface does not always make the underlying object immutable, so understand whether callers can reach the mutable instance.

For a small program, a public list may be acceptable. In a reusable domain model, protect invariants: methods like `AddItem` can validate quantities and update totals consistently.

## Complete example: word frequency

```vb
Option Strict On

Module Program
    Sub Main()
        Dim words As String() = {"tea", "rice", "tea", "beans", "rice", "tea"}
        Dim counts As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)

        For Each word As String In words
            Dim currentCount As Integer
            If counts.TryGetValue(word, currentCount) Then
                counts(word) = currentCount + 1
            Else
                counts.Add(word, 1)
            End If
        Next

        For Each entry As KeyValuePair(Of String, Integer) In counts
            Console.WriteLine($"{entry.Key}: {entry.Value}")
        Next
    End Sub
End Module
```

Do not treat dictionary iteration order as a presentation contract unless the chosen collection guarantees it. Sort results separately if stable display order matters.

## Exercises

1. Which collection fits an ordered task list that changes as tasks are added?
2. Why use `TryGetValue` instead of indexing when a dictionary key may be missing?
3. Which collection is designed to contain unique values?
4. What should you consider when using a custom object as a dictionary key?
5. Why avoid modifying a list inside a `For Each` over that list?
6. If display order matters, is a `HashSet(Of String)` a good primary structure?

### Exercise answers

1. `List(Of T)`.
2. It reports whether a key exists without throwing for a missing key.
3. `HashSet(Of T)`.
4. Stable equality and hash code behavior; changing key fields can make lookup fail.
5. The enumerator may detect structural modification and throw. Use a separate result or a controlled index loop.
6. No; use an ordered collection such as a list, and use a set alongside it if uniqueness checks are needed.

## Challenge: simple inventory lookup

Create a dictionary from product code to quantity. Add three products, update one quantity, safely look up an unknown code, and print the count of distinct products. Treat codes case-insensitively.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Dim inventory As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
        inventory.Add("TEA-01", 12)
        inventory.Add("RICE-02", 8)
        inventory.Add("BEAN-03", 5)

        inventory("tea-01") += 3

        Dim quantity As Integer
        If inventory.TryGetValue("MISSING-99", quantity) Then
            Console.WriteLine($"Quantity: {quantity}")
        Else
            Console.WriteLine("Product code was not found.")
        End If

        Console.WriteLine($"Distinct products: {inventory.Count}")
    End Sub
End Module
```

The comparer makes `TEA-01` and `tea-01` the same key. Validate codes and quantities at the input boundary before changing real inventory.

## Key takeaways

- Lists preserve sequence order and support resizing.
- Dictionaries map unique keys to values; use `TryGetValue` for uncertain keys.
- Sets enforce uniqueness according to their equality comparer.
- Custom equality and hash codes matter for object keys and set membership.
- Protect mutable collections when a class must preserve invariants.

## References

- [List(Of T)](https://learn.microsoft.com/dotnet/api/system.collections.generic.list-1)
- [Dictionary(Of TKey, TValue)](https://learn.microsoft.com/dotnet/api/system.collections.generic.dictionary-2)
- [HashSet(Of T)](https://learn.microsoft.com/dotnet/api/system.collections.generic.hashset-1)
- [Collections overview](https://learn.microsoft.com/dotnet/standard/collections/)
