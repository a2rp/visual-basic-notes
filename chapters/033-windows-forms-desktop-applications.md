# Chapter 033: Windows Forms Desktop Applications

Windows Forms (WinForms) is a .NET framework for building graphical desktop applications for Windows. A form is a window that contains controls such as buttons, labels, text boxes, and grids. The user interacts with controls, and event handlers respond to those actions. This chapter introduces the event-driven model and a maintainable way to organize a small form.

## Learning goals

You will understand forms and controls, set properties, handle events, validate text input, keep the UI responsive, use layout and accessibility features, and separate interface code from business logic.

## 1. Create a WinForms project

In Visual Studio, create a Visual Basic Windows Forms App project targeting a supported modern .NET version. The project includes a startup form and a visual designer. The exact template names vary by Visual Studio release. WinForms runs on Windows; do not assume the same project can run as a desktop UI on Linux or macOS.

The designer stores form layout and controls in generated code. Use the designer to add and arrange controls, and avoid manually editing generated `.Designer.vb` files unless you understand how the designer maintains them. Keep application logic in the form’s regular code file or separate classes.

## 2. Forms, controls, and properties

A `Form` is a window. Controls are visual components placed on it. Common controls include:

- `Label` displays text.
- `TextBox` accepts text input.
- `Button` starts an action.
- `CheckBox` represents an independent on/off choice.
- `RadioButton` represents one choice from a group.
- `ComboBox` offers a selection list.
- `DataGridView` displays tabular data.

Each control has properties such as `Name`, `Text`, `Enabled`, `Visible`, and size or layout settings. Give controls meaningful names (`saveButton`, `amountTextBox`) rather than leaving default names like `Button1`. The `Name` identifies a control in code; `Text` is the caption the user sees.

Set the form’s `Text` property for its title. Use `AcceptButton` and `CancelButton` where appropriate for keyboard interaction. Never use a label alone to communicate a critical error; also set focus or provide a clear accessible status.

## 3. Event-driven programming

WinForms is event-driven. The framework creates the form and runs a message loop. When the user clicks a button, the control raises an event. A handler responds:

```vb
Private Sub saveButton_Click(sender As Object, e As EventArgs) Handles saveButton.Click
    statusLabel.Text = "Saved"
End Sub
```

Visual Studio can generate a handler when you double-click a control in the designer. The `Handles` clause connects the method to the event. You can also use `AddHandler` when the connection is dynamic. Keep the handler short; it should read input, call a suitable service or calculation, and show the result.

Do not put a long calculation or network call directly on the UI thread. While an event handler is running synchronously, the UI may not repaint or accept input.

## 4. Read and validate user input

Text in a `TextBox` is always text. Parse it explicitly and show a helpful message if it is invalid:

```vb
Private Sub calculateButton_Click(sender As Object, e As EventArgs) Handles calculateButton.Click
    Dim price As Decimal
    If Not Decimal.TryParse(priceTextBox.Text, price) OrElse price < 0D Then
        MessageBox.Show("Enter a valid, nonnegative price.", "Check the price",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
        priceTextBox.Focus()
        priceTextBox.SelectAll()
        Return
    End If

    resultLabel.Text = $"Price: {price:C}"
End Sub
```

Separate parsing, range validation, and business rules. Use `ErrorProvider` for field-level feedback in larger forms. Do not rely solely on input masks or UI validation; shared business rules belong in a reusable layer so other entry points receive the same protection.

## 5. Layout and resizing

Use layout containers such as `TableLayoutPanel` and `FlowLayoutPanel` to keep controls aligned as a form changes size. `Anchor` keeps a control’s distance from selected edges; `Dock` attaches a control to an edge or fills the remaining area. Avoid positioning every control with fixed pixel coordinates if the form must resize or support different display scaling.

Set sensible minimum sizes and test at different window dimensions and DPI settings. Use consistent spacing and alignment. A crowded form is difficult to use and may hide important actions.

## 6. Data binding and lists

WinForms supports data binding between controls and objects or collections. `BindingSource` can mediate between a data source and controls. `DataGridView` can display rows from a list or table. Binding reduces manual control updates, but the data model still needs validation and clear ownership. Understand whether changes in the UI immediately update the underlying objects or require an explicit save.

For an editable list, ensure buttons and keyboard actions remain available to users who do not use a mouse. Provide empty-state messaging and validate data before persistence.

## 7. Async operations and the UI thread

Use `Async` event handlers for asynchronous work such as network requests. A WinForms handler can be `Async Sub` because event signatures require a `Sub`, but catch expected exceptions inside it because callers cannot await it:

```vb
Private Async Sub loadButton_Click(sender As Object, e As EventArgs) Handles loadButton.Click
    loadButton.Enabled = False
    Try
        Dim text As String = Await File.ReadAllTextAsync(filePath)
        resultTextBox.Text = text
    Catch ex As IOException
        MessageBox.Show("The file could not be loaded.")
    Finally
        loadButton.Enabled = True
    End Try
End Sub
```

WinForms normally resumes an awaited operation on the UI context, allowing safe control updates. Do not update controls from a background thread. For CPU-heavy work, use a background task and marshal results appropriately. Disable duplicate actions or otherwise prevent conflicting requests while work is in progress.

## 8. Accessibility and usability

Use meaningful labels and keyboard access. Set `AccessibleName` and `AccessibleDescription` when a control’s purpose is not clear from its text. Ensure tab order follows a logical path, buttons have descriptive captions, and error messages are announced or easy to discover. Do not communicate status using color alone. Test with keyboard-only navigation and screen-reader tools where possible.

## 9. Separate UI from business rules

Forms should coordinate user interactions rather than contain every calculation and persistence rule. Move reusable logic into classes or services:

```vb
Public Class PriceCalculator
    Public Function AddTax(price As Decimal, rate As Decimal) As Decimal
        If price < 0D OrElse rate < 0D Then
            Throw New ArgumentOutOfRangeException()
        End If
        Return price * (1D + rate)
    End Function
End Class
```

The event handler can validate the text, call the calculator, and display the result. This makes the calculation testable without launching a form and keeps event handlers manageable.

## Complete example: simple total form

Create a form in the designer with `priceTextBox`, `quantityTextBox`, `calculateButton`, and `resultLabel`. Add this handler to the form code:

```vb
Option Strict On

Private Sub calculateButton_Click(sender As Object, e As EventArgs) Handles calculateButton.Click
    Dim price As Decimal
    Dim quantity As Integer

    If Not Decimal.TryParse(priceTextBox.Text, price) OrElse price < 0D Then
        MessageBox.Show("Enter a valid nonnegative unit price.")
        priceTextBox.Focus()
        Return
    End If

    If Not Integer.TryParse(quantityTextBox.Text, quantity) OrElse quantity <= 0 Then
        MessageBox.Show("Enter a positive whole-number quantity.")
        quantityTextBox.Focus()
        Return
    End If

    Dim total As Decimal = price * quantity
    resultLabel.Text = $"Total: {total:C}"
End Sub
```

Use layout panels and set labels so users know what values and units to enter. This simple form calculates in its handler; move the calculation into a separate service as the application grows.

## Exercises

1. What is a form, and what is a control?
2. What does a button click handler do?
3. Why should a `TextBox` value be parsed before calculation?
4. Why can a long synchronous operation make a form look frozen?
5. What do `Anchor` and `Dock` help with?
6. Why move business rules out of the form class?

### Exercise answers

1. A form is a window; a control is a component placed on it, such as a button or text box.
2. It responds to the click event and coordinates the requested action.
3. The text might be blank or malformed and cannot safely be assumed to be numeric.
4. The UI thread is busy and cannot process paint or input messages until the operation returns.
5. They help controls adapt their position or size when the form resizes.
6. Business logic becomes reusable and testable without launching the UI, and event handlers stay focused.

## Challenge: greeting form

Create a form with a name text box, a greet button, and a result label. Reject blank input, trim extra spaces, show a greeting, and put keyboard focus back in the name box after invalid input. Add an accessible label and set a useful tab order.

### Sample solution

```vb
Private Sub greetButton_Click(sender As Object, e As EventArgs) Handles greetButton.Click
    Dim name As String = nameTextBox.Text.Trim()
    If String.IsNullOrWhiteSpace(name) Then
        resultLabel.Text = "Please enter your name."
        nameTextBox.Focus()
        Return
    End If

    resultLabel.Text = $"Welcome, {name}!"
End Sub
```

In the designer, set the label’s `Text` to “Your name” or associate it with the text box. Set a descriptive `AccessibleName` if the screen-reader experience needs additional context. Test using only Tab, Shift+Tab, Space, and Enter.

## Key takeaways

- WinForms is a Windows desktop UI framework built around forms, controls, and events.
- Use the designer for layout and keep business logic out of generated files.
- Parse and validate all text input; show actionable feedback.
- Keep the UI responsive with asynchronous I/O and update controls on the UI thread.
- Use layouts, keyboard navigation, and accessibility properties intentionally.
- Move reusable rules into classes or services that can be tested independently.

## References

- [Windows Forms overview](https://learn.microsoft.com/dotnet/desktop/winforms/overview/)
- [Create a new WinForms app](https://learn.microsoft.com/dotnet/desktop/winforms/get-started/create-app-visual-studio)
- [Controls overview](https://learn.microsoft.com/dotnet/desktop/winforms/controls/overview)
- [Windows Forms events](https://learn.microsoft.com/dotnet/desktop/winforms/forms/events)
- [Windows Forms data binding](https://learn.microsoft.com/dotnet/desktop/winforms/data/overview)
