# Chapter 039: Capstone—Console Expense Tracker

This capstone combines console input, validation, classes, collections, LINQ, dates, JSON, file I/O, and error handling. The goal is not to build a production finance system; it is to practice connecting beginner concepts into one small application with clear boundaries and recoverable data.

## What you will build

The program lets a person add an expense, list saved expenses, and view totals by category. Each expense has a date, description, category, and amount. Data is saved as JSON in the current user’s local application data folder so it survives program restarts.

### Requirements

- Accept only a valid date and a positive decimal amount.
- Reject blank descriptions and categories.
- Keep records in a typed `List(Of Expense)`.
- Save and load data using JSON.
- Display totals using current-culture currency formatting.
- Handle a missing or unreadable data file without crashing on startup.

## 1. Create the project

Create a Visual Basic Console App using a supported modern .NET SDK. Add a file named `Program.vb`. The example uses `System.Text.Json`, which is included in modern .NET. Set `Option Strict On` so conversions must be explicit.

Use a small `Expense` class to keep related fields together. A list of separate arrays would make it easy to mismatch a date with the wrong amount. A class lets each record carry all of its data.

## 2. Complete implementation

```vb
Option Strict On
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Text.Json

Public Class Expense
    Public Property DateIncurred As DateTime
    Public Property Description As String
    Public Property Category As String
    Public Property Amount As Decimal
End Class

Module Program
    Private ReadOnly DataFile As String = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "VisualBasicExpenseTracker",
        "expenses.json")

    Private ReadOnly JsonOptions As New JsonSerializerOptions With {
        .WriteIndented = True,
        .PropertyNamingPolicy = JsonNamingPolicy.CamelCase
    }

    Sub Main()
        Dim expenses As List(Of Expense) = LoadExpenses()
        Dim keepRunning As Boolean = True

        While keepRunning
            Console.WriteLine()
            Console.WriteLine("Expense Tracker")
            Console.WriteLine("1. Add expense")
            Console.WriteLine("2. List expenses")
            Console.WriteLine("3. Category summary")
            Console.WriteLine("4. Exit")
            Console.Write("Choose 1-4: ")

            Select Case If(Console.ReadLine(), String.Empty).Trim()
                Case "1"
                    If AddExpense(expenses) Then SaveExpenses(expenses)
                Case "2"
                    ListExpenses(expenses)
                Case "3"
                    ShowSummary(expenses)
                Case "4"
                    keepRunning = False
                Case Else
                    Console.WriteLine("Choose one of the listed options.")
            End Select
        End While

        Console.WriteLine("Goodbye.")
    End Sub

    Private Function AddExpense(expenses As List(Of Expense)) As Boolean
        Console.Write("Date (yyyy-MM-dd): ")
        Dim dateText As String = If(Console.ReadLine(), String.Empty).Trim()
        Dim expenseDate As DateTime
        If Not DateTime.TryParseExact(dateText, "yyyy-MM-dd",
                                      CultureInfo.InvariantCulture,
                                      DateTimeStyles.None, expenseDate) Then
            Console.WriteLine("Use a date like 2026-12-31.")
            Return False
        End If

        Console.Write("Description: ")
        Dim description As String = If(Console.ReadLine(), String.Empty).Trim()
        If String.IsNullOrWhiteSpace(description) Then
            Console.WriteLine("Description cannot be blank.")
            Return False
        End If

        Console.Write("Category: ")
        Dim category As String = If(Console.ReadLine(), String.Empty).Trim()
        If String.IsNullOrWhiteSpace(category) Then
            Console.WriteLine("Category cannot be blank.")
            Return False
        End If

        Console.Write("Amount: ")
        Dim amountText As String = If(Console.ReadLine(), String.Empty)
        Dim amount As Decimal
        If Not Decimal.TryParse(amountText, amount) OrElse amount <= 0D Then
            Console.WriteLine("Enter a positive amount.")
            Return False
        End If

        expenses.Add(New Expense With {
            .DateIncurred = expenseDate,
            .Description = description,
            .Category = category,
            .Amount = amount
        })
        Console.WriteLine("Expense added.")
        Return True
    End Function

    Private Sub ListExpenses(expenses As List(Of Expense))
        If expenses.Count = 0 Then
            Console.WriteLine("No expenses saved yet.")
            Return
        End If

        For Each expense As Expense In expenses.OrderBy(Function(item) item.DateIncurred)
            Console.WriteLine($"{expense.DateIncurred:yyyy-MM-dd} | " &
                              $"{expense.Category} | {expense.Description} | " &
                              $"{expense.Amount:C}")
        Next
    End Sub

    Private Sub ShowSummary(expenses As List(Of Expense))
        If expenses.Count = 0 Then
            Console.WriteLine("No expenses to summarize.")
            Return
        End If

        Dim groups = From expense In expenses
                     Group By Key = expense.Category Into Items = Group
                     Order By Key

        For Each group In groups
            Dim total As Decimal = group.Items.Sum(Function(item) item.Amount)
            Console.WriteLine($"{group.Key}: {total:C}")
        Next

        Console.WriteLine($"Grand total: {expenses.Sum(Function(item) item.Amount):C}")
    End Sub

    Private Function LoadExpenses() As List(Of Expense)
        If Not File.Exists(DataFile) Then Return New List(Of Expense)()
        Try
            Dim json As String = File.ReadAllText(DataFile)
            Dim loaded As List(Of Expense) =
                JsonSerializer.Deserialize(Of List(Of Expense))(json, JsonOptions)
            If loaded Is Nothing Then Return New List(Of Expense)()
            Return loaded.Where(Function(item) item IsNot Nothing AndAlso
                                Not String.IsNullOrWhiteSpace(item.Description) AndAlso
                                Not String.IsNullOrWhiteSpace(item.Category) AndAlso
                                item.Amount > 0D).ToList()
        Catch ex As JsonException
            Console.WriteLine("Saved data is invalid; starting with an empty list.")
        Catch ex As IOException
            Console.WriteLine("Saved data could not be read; starting with an empty list.")
        Catch ex As UnauthorizedAccessException
            Console.WriteLine("Saved data is inaccessible; starting with an empty list.")
        End Try
        Return New List(Of Expense)()
    End Function

    Private Sub SaveExpenses(expenses As List(Of Expense))
        Try
            Directory.CreateDirectory(Path.GetDirectoryName(DataFile))
            Dim json As String = JsonSerializer.Serialize(expenses, JsonOptions)
            File.WriteAllText(DataFile, json)
            Console.WriteLine("Changes saved.")
        Catch ex As IOException
            Console.WriteLine("Could not save the expenses.")
        Catch ex As UnauthorizedAccessException
            Console.WriteLine("The app cannot write to its data folder.")
        End Try
    End Sub
End Module
```

## 3. Understand the design

`Main` owns the menu loop and the list. Each menu option calls one focused procedure. `AddExpense` validates input before changing the list. `SaveExpenses` runs only after a successful addition. `LoadExpenses` handles a first run and malformed or inaccessible data. `ListExpenses` and `ShowSummary` do not change saved records.

The date uses an exact invariant format, so `2026-12-31` is unambiguous. The amount uses the current culture, which is convenient for local console input but means the accepted decimal separator depends on the user’s regional settings. For a file or API, choose an explicit invariant format.

The sample filters invalid records after JSON deserialization, but a real application should also report data repair clearly rather than silently discarding user entries. `File.WriteAllText` overwrites the JSON file, so production software should use a safer backup or replacement strategy and consider concurrent writes.

## 4. Run and test manually

Build and run from the project directory. Test each menu choice. Add a valid expense, exit, restart, and confirm the record remains. Try blank fields, an invalid date, zero amount, negative amount, and a nonnumeric amount. Verify that the application recovers from malformed JSON by making a backup copy first and testing against a disposable data file.

Check totals by hand with two or three records. If category names differ only in casing or spaces, decide whether they should be one category. The current code trims outer spaces but treats category text case-sensitively. Update the grouping or normalize category names if the product rule requires otherwise.

Also decide whether future dates are valid for the tracker. The sample accepts any valid calendar date; a real product may need to reject future-dated expenses or distinguish planned expenses from completed ones. Define the rule explicitly and add tests at the boundary.

## Exercises

1. Which class represents one saved record, and which collection holds all records?
2. Why does `AddExpense` return `False` when validation fails?
3. Why is the date parsed with `TryParseExact` and invariant culture?
4. What happens if the data file does not exist at startup?
5. What changes would be needed to summarize by month instead of category?
6. Name one risk of the sample’s direct `WriteAllText` save operation.

### Exercise answers

1. `Expense` represents one record; `List(Of Expense)` holds the records.
2. The caller saves only after an expense has been validated and added.
3. It requires one predictable date format and avoids regional month/day ambiguity.
4. `LoadExpenses` returns an empty list so the app starts normally.
5. Group by a year/month key derived from `DateIncurred`, then sum each group.
6. A crash or write failure could leave the only file incomplete; use a tested replacement and backup strategy for important data.

## Challenge: add monthly filtering

Extend the menu with an option to show expenses for a requested month. Ask for a month in `yyyy-MM` format, validate it, filter the list, and display a subtotal. Handle a month with no expenses.

### Sample solution

```vb
Private Sub ShowMonth(expenses As List(Of Expense))
    Console.Write("Month (yyyy-MM): ")
    Dim input As String = If(Console.ReadLine(), String.Empty).Trim()
    Dim month As DateTime
    If Not DateTime.TryParseExact(input, "yyyy-MM",
                                  CultureInfo.InvariantCulture,
                                  DateTimeStyles.None, month) Then
        Console.WriteLine("Use a month like 2026-12.")
        Return
    End If

    Dim matches = expenses.Where(Function(item) item.DateIncurred.Year = month.Year AndAlso
                                item.DateIncurred.Month = month.Month).ToList()
    If matches.Count = 0 Then
        Console.WriteLine("No expenses for that month.")
        Return
    End If

    ListExpenses(matches)
    Console.WriteLine($"Month total: {matches.Sum(Function(item) item.Amount):C}")
End Sub
```

Add a menu case that calls `ShowMonth(expenses)`. Consider extracting date parsing into a helper if multiple menu actions need the same month input.

## Key takeaways

- A capstone combines data types, validation, classes, collections, LINQ, JSON, files, and error handling.
- Validate at input boundaries before changing application state.
- Keep menu handling, calculations, and persistence in separate procedures.
- Test first-run, restart, invalid input, empty data, and malformed files.
- Define culture and data-recovery rules before treating the example as real financial software.

## References

- [Console input and output](https://learn.microsoft.com/dotnet/api/system.console)
- [System.Text.Json](https://learn.microsoft.com/dotnet/standard/serialization/system-text-json/overview)
- [LINQ](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/concepts/linq/)
- [File and directory I/O](https://learn.microsoft.com/dotnet/standard/io/)
