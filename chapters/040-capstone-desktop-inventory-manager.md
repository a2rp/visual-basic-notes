# Chapter 040: Capstone—Desktop Inventory Manager

This capstone applies Visual Basic, classes, validation, collections, JSON persistence, and Windows Forms events to a small inventory application. Users can view items, add a product, remove a selected product, and save the inventory between runs. The exercise emphasizes keeping business rules separate from the form and giving clear feedback.

## What you will build

The app stores product name, SKU, quantity, and unit price. A `DataGridView` displays inventory. Text boxes collect input. Add and remove buttons update the list, and the application saves JSON in the current user’s local application data folder.

### Requirements

- Reject blank product names or SKUs.
- Require nonnegative quantity and positive price.
- Treat SKUs as unique, case-insensitively.
- Display records in a grid and support removal of a selected row.
- Load and save JSON with useful error messages.
- Keep calculations and validation in a service, not scattered across click handlers.

### Worked example: add a product

Enter `Wireless Mouse` as the name, `MSE-100` as the SKU, `12` as the quantity, and `24.99` as the unit price. When the user selects **Add**, the form should parse `12` as an `Integer` and `24.99` as a `Decimal`, create an `InventoryItem`, and pass it to `InventoryService.Add`. The service accepts the item and the grid shows one row. If the user then enters `mse-100` with different capitalization, the service rejects it because SKUs are unique without regard to letter case. If the quantity is `many`, parsing fails before the service is called and the form displays a helpful validation message. This example traces one normal path and two invalid inputs through the app's separate UI and business-rule layers.

## 1. Create the Windows Forms project

Create a Visual Basic Windows Forms App targeting a supported modern .NET version. In the designer, add these controls and assign their `Name` properties:

- `nameTextBox`, `skuTextBox`, `quantityTextBox`, `priceTextBox`
- `inventoryGrid` (`DataGridView`)
- `addButton`, `removeButton`, `saveButton`
- `statusLabel`

Make the grid read-only for this first version; editing through text boxes keeps validation in one place. Set useful labels, tab order, column widths, and accessible names. Use layout panels so the form adapts to resizing. The code below assumes the controls already exist in the designer.

## 2. Define the inventory item and service

Keep each item’s data together. The service owns business rules and provides operations the form can call:

```vb
Option Strict On
Imports System
Imports System.Collections.Generic
Imports System.Linq

Public Class InventoryItem
    Public Property Name As String
    Public Property Sku As String
    Public Property Quantity As Integer
    Public Property UnitPrice As Decimal
End Class

Public Class InventoryService
    Private ReadOnly _items As List(Of InventoryItem)

    Public Sub New(items As IEnumerable(Of InventoryItem))
        _items = If(items, Enumerable.Empty(Of InventoryItem)()).ToList()
    End Sub

    Public ReadOnly Property Items As IReadOnlyList(Of InventoryItem)
        Get
            Return _items.AsReadOnly()
        End Get
    End Property

    Public Sub Add(item As InventoryItem)
        If item Is Nothing Then Throw New ArgumentNullException(NameOf(item))
        If String.IsNullOrWhiteSpace(item.Name) Then
            Throw New ArgumentException("Name is required.", NameOf(item))
        End If
        If String.IsNullOrWhiteSpace(item.Sku) Then
            Throw New ArgumentException("SKU is required.", NameOf(item))
        End If
        If item.Quantity < 0 Then Throw New ArgumentOutOfRangeException(NameOf(item.Quantity))
        If item.UnitPrice <= 0D Then Throw New ArgumentOutOfRangeException(NameOf(item.UnitPrice))
        If _items.Any(Function(existing) String.Equals(
            existing.Sku, item.Sku, StringComparison.OrdinalIgnoreCase)) Then
            Throw New InvalidOperationException("That SKU already exists.")
        End If
        _items.Add(item)
    End Sub

    Public Function RemoveBySku(sku As String) As Boolean
        Dim match As InventoryItem = _items.FirstOrDefault(Function(item) String.Equals(
            item.Sku, sku, StringComparison.OrdinalIgnoreCase))
        If match Is Nothing Then Return False
        Return _items.Remove(match)
    End Function
End Class
```

The `Items` property returns a read-only view so callers do not bypass the service’s rules. For a larger app, add update operations rather than letting the grid mutate the model directly. A SKU is compared with ordinal case-insensitive rules because it is an identifier, not natural-language text.

## 3. Load saved data and bind the grid

In the form code, keep a service and binding source. `BindingSource` connects data to the grid and allows a refresh after changes:

```vb
Imports System.ComponentModel
Imports System.IO
Imports System.Text.Json

Public Class MainForm
    Private ReadOnly _dataFile As String = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "VisualBasicInventoryManager", "inventory.json")
    Private ReadOnly _jsonOptions As New JsonSerializerOptions With {.WriteIndented = True}
    Private _service As InventoryService
    Private ReadOnly _source As New BindingSource()

    Public Sub New()
        InitializeComponent()
        _service = New InventoryService(LoadItems())
        _source.DataSource = _service.Items.ToList()
        inventoryGrid.AutoGenerateColumns = True
        inventoryGrid.ReadOnly = True
        inventoryGrid.SelectionMode = DataGridViewSelectionMode.FullRowSelect
        inventoryGrid.MultiSelect = False
        inventoryGrid.DataSource = _source
    End Sub
End Class
```

In a production app, expose display-only properties such as `LineValue = Quantity * UnitPrice` or create a presentation model. Configure currency formatting for the grid’s price column after it is generated. Handle the case where the grid contains no selected row.

## 4. Validate and add an item

The add button handler parses each text box, creates a model, then calls the service. The service repeats essential validation so it protects future entry points too:

```vb
Private Sub addButton_Click(sender As Object, e As EventArgs) Handles addButton.Click
    Dim quantity As Integer
    Dim price As Decimal
    If String.IsNullOrWhiteSpace(nameTextBox.Text) OrElse
       String.IsNullOrWhiteSpace(skuTextBox.Text) Then
        statusLabel.Text = "Name and SKU are required."
        Return
    End If
    If Not Integer.TryParse(quantityTextBox.Text, quantity) OrElse quantity < 0 Then
        statusLabel.Text = "Quantity must be a nonnegative whole number."
        quantityTextBox.Focus()
        Return
    End If
    If Not Decimal.TryParse(priceTextBox.Text, price) OrElse price <= 0D Then
        statusLabel.Text = "Price must be a positive amount."
        priceTextBox.Focus()
        Return
    End If

    Try
        _service.Add(New InventoryItem With {
            .Name = nameTextBox.Text.Trim(),
            .Sku = skuTextBox.Text.Trim(),
            .Quantity = quantity,
            .UnitPrice = price
        })
        RefreshGrid()
        SaveItems()
        statusLabel.Text = "Item added."
    Catch ex As InvalidOperationException
        statusLabel.Text = ex.Message
    Catch ex As ArgumentException
        statusLabel.Text = "Check the item details and try again."
    End Try
End Sub
```

`RefreshGrid` can replace the binding source’s data and reset the grid:

```vb
Private Sub RefreshGrid()
    _source.DataSource = _service.Items.ToList()
    _source.ResetBindings(False)
End Sub
```

An alternative is to expose a `BindingList(Of InventoryItem)` from the service. That keeps additions synchronized automatically but requires care not to let callers mutate invalid state. Start with explicit refresh for simplicity.

## 5. Remove a selected item

The selected grid row’s `DataBoundItem` is the underlying object. Remove by its SKU through the service, then refresh and save:

```vb
Private Sub removeButton_Click(sender As Object, e As EventArgs) Handles removeButton.Click
    If inventoryGrid.CurrentRow Is Nothing Then
        statusLabel.Text = "Select an item to remove."
        Return
    End If

    Dim selected As InventoryItem = TryCast(inventoryGrid.CurrentRow.DataBoundItem, InventoryItem)
    If selected Is Nothing Then
        statusLabel.Text = "The selected row is unavailable."
        Return
    End If

    If _service.RemoveBySku(selected.Sku) Then
        RefreshGrid()
        SaveItems()
        statusLabel.Text = "Item removed."
    End If
End Sub
```

A production app should confirm destructive actions when removal is difficult to undo. Consider a soft-delete or an undo feature if inventory history matters.

## 6. JSON persistence

`LoadItems` should return an empty list on first run and handle invalid or inaccessible data. `SaveItems` creates the directory and writes serialized data:

```vb
Private Function LoadItems() As List(Of InventoryItem)
    If Not File.Exists(_dataFile) Then Return New List(Of InventoryItem)()
    Try
        Dim json As String = File.ReadAllText(_dataFile)
        Dim loaded As List(Of InventoryItem) =
            JsonSerializer.Deserialize(Of List(Of InventoryItem))(json, _jsonOptions)
        If loaded Is Nothing Then Return New List(Of InventoryItem)()
        Return loaded
    Catch ex As JsonException
        MessageBox.Show("Inventory data is invalid.", "Load error")
    Catch ex As IOException
        MessageBox.Show("Inventory data could not be read.", "Load error")
    Catch ex As UnauthorizedAccessException
        MessageBox.Show("The application cannot access its data folder.", "Load error")
    End Try
    Return New List(Of InventoryItem)()
End Function

Private Sub SaveItems()
    Try
        Directory.CreateDirectory(Path.GetDirectoryName(_dataFile))
        Dim json As String = JsonSerializer.Serialize(_service.Items, _jsonOptions)
        File.WriteAllText(_dataFile, json)
    Catch ex As IOException
        MessageBox.Show("Inventory could not be saved.", "Save error")
    Catch ex As UnauthorizedAccessException
        MessageBox.Show("The application cannot write to its data folder.", "Save error")
    End Try
End Sub
```

`WriteAllText` replaces the file. For important inventory data, use a temporary file, verify the write, keep a backup, and plan for concurrent access. Validate loaded records as well; saved JSON may be edited or corrupted.

## 7. Test and improve the application

Test the service independently: valid add, duplicate SKU, blank fields, negative quantity, and nonpositive price. Test persistence with a temporary directory. In the UI, test keyboard navigation, empty inventory, no row selected, long names, repeated additions, and restarting after save.

Potential improvements include search, category, low-stock warnings, CSV export, editing, and summaries. Add one feature at a time. Keep business rules in the service and UI-only behavior in the form. Do not put real customer or inventory data in source control or sample files.

## Exercises

1. Why does the service compare SKUs with `OrdinalIgnoreCase`?
2. Why validate input in both the form and the service?
3. What should happen if the user clicks Remove with no selected row?
4. Why use a read-only view of the item list?
5. Name two cases that should be tested for persistence.
6. What weakness does direct `File.WriteAllText` have for important data?

### Exercise answers

1. SKUs are identifiers and should match independently of natural-language culture; casing differences should not create duplicate codes.
2. The form gives immediate feedback, while the service protects its invariant for any caller such as tests or imports.
3. Show a clear message and leave the data unchanged.
4. It prevents form code from bypassing the service’s validation and state rules.
5. First run with no file, save and restart, malformed JSON, and inaccessible storage are useful cases.
6. A failed or interrupted write may leave the only copy incomplete; a safer replacement and backup strategy is needed.

## Challenge: low-stock filter

Add a button that shows only products whose quantity is below a configurable threshold. Keep the original inventory unchanged and display a message if no products match.

### Sample solution

```vb
Private Sub ShowLowStock(threshold As Integer)
    If threshold < 0 Then Throw New ArgumentOutOfRangeException(NameOf(threshold))
    Dim lowStock As List(Of InventoryItem) = _service.Items _
        .Where(Function(item) item.Quantity < threshold) _
        .OrderBy(Function(item) item.Name) _
        .ToList()

    If lowStock.Count = 0 Then
        statusLabel.Text = "No items are below the threshold."
        Return
    End If

    _source.DataSource = lowStock
    _source.ResetBindings(False)
    statusLabel.Text = $"Showing {lowStock.Count} low-stock items."
End Sub
```

Add a “Show all” action that calls `RefreshGrid`. Filtering changes only the view, not the underlying inventory. A complete feature should validate the threshold input and preserve the last filter state clearly.

## Key takeaways

- Use a domain class for inventory records and a service for validation and rules.
- Bind a read-only view to the grid and update records through controlled operations.
- Validate UI text before conversion and enforce essential rules in the service.
- Persist JSON with error handling and verify loaded data.
- Test business logic separately from WinForms controls.
- Plan for backups, upgrades, accessibility, and user data protection before real use.

## References

- [Windows Forms overview](https://learn.microsoft.com/dotnet/desktop/winforms/overview/)
- [DataGridView control](https://learn.microsoft.com/dotnet/desktop/winforms/controls/datagridview-control-windows-forms)
- [System.Text.Json](https://learn.microsoft.com/dotnet/standard/serialization/system-text-json/overview)
- [BindingSource component](https://learn.microsoft.com/dotnet/api/system.windows.forms.bindingsource)
