# Chapter 034: WPF Desktop Applications and Data Binding

Windows Presentation Foundation (WPF) is a Windows desktop UI framework for .NET. WPF describes much of its interface in XAML, a declarative markup language, and connects that interface to Visual Basic code. Data binding keeps the view connected to application data, while layout panels adapt to different sizes. This chapter introduces the concepts and a small view-model example.

## Learning goals

You will recognize WPF project files, understand XAML and code-behind, arrange controls with panels, bind UI properties to objects, notify the view of changes, and understand the Model-View-ViewModel (MVVM) pattern.

## 1. Create a WPF project

In Visual Studio, create a Visual Basic WPF Application project targeting a supported modern .NET version. WPF runs on Windows. A typical project contains `App.xaml`, `MainWindow.xaml`, their code-behind files, and a project file configured with the Windows desktop SDK. Template names and target versions vary by Visual Studio release.

The `.xaml` file describes visual elements. A matching `.xaml.vb` partial class provides event handlers and startup code. Visual Studio generates connection code between named XAML elements and the partial class. Avoid editing generated intermediate files; keep authored code in the XAML and code-behind files or separate classes.

## 2. XAML describes the visual tree

XAML is declarative markup that instantiates .NET objects and assigns properties. A simple window might contain a grid, text box, button, and label:

```xml
<Window x:Class="WpfNotes.MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Study Helper" Height="220" Width="360">
    <Grid Margin="16">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="Auto" />
            <RowDefinition Height="*" />
        </Grid.RowDefinitions>
        <TextBox x:Name="nameTextBox" Grid.Row="0" Margin="0,0,0,8" />
        <Button x:Name="greetButton" Grid.Row="1" Content="Greet" />
        <TextBlock x:Name="messageTextBlock" Grid.Row="2" Margin="0,8,0,0" />
    </Grid>
</Window>
```

The `Grid` is a layout panel. Its rows define how children are arranged; `Auto` sizes to content and `*` takes remaining space. Prefer layout panels such as `Grid`, `StackPanel`, and `DockPanel` over absolute pixel positioning so the UI can resize.

## 3. Code-behind and events

Code-behind handles window behavior and can respond to control events. A XAML button can declare `Click="GreetButton_Click"`, and the partial class can implement that handler:

```vb
Private Sub GreetButton_Click(sender As Object, e As RoutedEventArgs)
    Dim name As String = nameTextBox.Text.Trim()
    If String.IsNullOrWhiteSpace(name) Then
        messageTextBlock.Text = "Enter a name first."
        nameTextBox.Focus()
        Return
    End If
    messageTextBlock.Text = $"Welcome, {name}!"
End Sub
```

Code-behind is appropriate for view-specific actions and small examples. As application rules grow, move them into a model, service, or view model so they can be tested without constructing a window.

## 4. Data binding connects UI to data

Binding connects a target dependency property in the UI to a source property on an object. For example:

```xml
<TextBox Text="{Binding Name, UpdateSourceTrigger=PropertyChanged}" />
<TextBlock Text="{Binding Greeting}" />
```

The source object is typically assigned to the window’s `DataContext`. The binding path `Name` refers to a public property on that object. The default binding mode depends on the target property; text input often needs `TwoWay` binding so changes flow back to the source.

When the source object changes after binding, WPF needs notification to refresh the view. Implement `INotifyPropertyChanged` and raise `PropertyChanged` for the changed property. Without notification, a binding may display only the initial value.

## 5. A small view model

The view model exposes data and actions for the view. Here is a simplified greeting view model:

```vb
Imports System.ComponentModel

Public Class GreetingViewModel
    Implements INotifyPropertyChanged

    Private _name As String = String.Empty

    Public Property Name As String
        Get
            Return _name
        End Get
        Set(value As String)
            If _name = value Then Return
            _name = value
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(Name)))
            RaiseEvent PropertyChanged(Me, New PropertyChangedEventArgs(NameOf(Greeting)))
        End Set
    End Property

    Public ReadOnly Property Greeting As String
        Get
            If String.IsNullOrWhiteSpace(Name) Then Return "Type your name above."
            Return $"Welcome, {Name.Trim()}!"
        End Get
    End Property

    Public Event PropertyChanged As PropertyChangedEventHandler _
        Implements INotifyPropertyChanged.PropertyChanged
End Class
```

Set the window’s data context in its constructor after `InitializeComponent()`:

```vb
Public Sub New()
    InitializeComponent()
    DataContext = New GreetingViewModel()
End Sub
```

When `Name` changes, the view model raises notification for both `Name` and the computed `Greeting`. The UI can then update automatically. Production view models often use a reusable base class to avoid repeating notification code.

## 6. Commands and MVVM

In MVVM, the **Model** represents application data and rules, the **View** is the XAML interface, and the **ViewModel** exposes view-ready properties and commands. A command implements `ICommand` and allows a button to invoke behavior through a binding instead of a code-behind click handler. A command can also report whether it is currently enabled.

MVVM is useful for separating UI from application behavior and testing view logic. It is not required for every tiny screen, and an overengineered command framework can make a beginner app harder to follow. Start with data binding and one simple command when the project benefits from the separation.

## 7. Validation, converters, and collections

Bindings can use validation rules and value converters to adapt values. Prefer keeping domain validation in the model or view model; converters should generally perform presentation transformations, not business decisions. Binding errors can appear in Visual Studio’s output window, so inspect it when a property fails to update.

For collections, WPF can bind an `ItemsControl`, `ListBox`, or `DataGrid` to an item source. `ObservableCollection(Of T)` notifies the UI when items are added or removed. Each item may also need property-change notifications if its properties change after being displayed. Binding does not automatically persist data; saving remains an explicit application responsibility.

## 8. Responsive layout, accessibility, and threading

Use layout panels, shared styles, and resource dictionaries to keep an interface consistent. Test window resizing, different display scaling, keyboard navigation, and high-contrast themes. Set accessible names and labels, preserve visible focus, and do not communicate meaning by color alone.

WPF controls have thread affinity. Long-running synchronous work on the UI thread makes the application unresponsive. Use asynchronous APIs for I/O, and update bound data on the correct UI context. Avoid blocking on tasks with `.Wait()` or `.Result`.

## Complete example: bind a greeting

Create a WPF window with a `TextBox` and `TextBlock`. Use the view model above and set `DataContext` in the constructor. Then use these bindings:

```xml
<StackPanel Margin="20">
    <TextBox Text="{Binding Name, UpdateSourceTrigger=PropertyChanged}"
             AutomationProperties.Name="Your name" />
    <TextBlock Text="{Binding Greeting}" Margin="0,12,0,0" />
</StackPanel>
```

When a user types, `Name` updates. The view model raises notifications, and the `Greeting` text changes. The sample leaves the default binding mode to demonstrate how WPF infers it for the text box; specify `Mode=TwoWay` explicitly when the intended direction should be obvious.

## Exercises

1. What does XAML describe in a WPF application?
2. What is `DataContext` used for?
3. Why does a changing source object often implement `INotifyPropertyChanged`?
4. What is the purpose of `ObservableCollection(Of T)`?
5. Name the three parts of MVVM.
6. Why should long synchronous work not run on the UI thread?

### Exercise answers

1. It declares UI objects and their properties in markup.
2. It provides the source object that bindings resolve property paths against.
3. It notifies the binding engine so the UI can refresh when a property changes.
4. It notifies the UI when items are added or removed from a bound collection.
5. Model, View, and ViewModel.
6. The UI thread cannot process input or repaint during the work, so the window appears frozen.

## Challenge: task list binding

Create a view model with an `ObservableCollection(Of String)` and a property for a new task. Bind a `ListBox` to the collection and a `TextBox` to the new-task property. Add a command or button handler that rejects blank text, appends the task, and clears the input.

### Sample solution outline

1. Declare `Public Property Tasks As New ObservableCollection(Of String)()`.
2. Implement `INotifyPropertyChanged` for `NewTask` so clearing it updates the text box.
3. In the add operation, trim `NewTask`, return if blank, add it to `Tasks`, and set `NewTask = String.Empty`.
4. Bind `ListBox.ItemsSource` to `Tasks` and `TextBox.Text` to `NewTask` with `Mode=TwoWay` and `UpdateSourceTrigger=PropertyChanged`.

The exercise practices the correct model-view separation without requiring a large command framework. A complete implementation can use an `ICommand` for the add action and should include keyboard access and validation feedback.

## Key takeaways

- WPF uses XAML for UI structure and Visual Basic for application behavior.
- Layout panels adapt the interface; avoid relying on fixed coordinates.
- Data binding connects a UI property to a source property through `DataContext`.
- `INotifyPropertyChanged` updates bindings when source properties change.
- MVVM separates Model, View, and ViewModel; use it when the separation helps.
- Keep work off the UI thread and include keyboard and accessibility support.

## References

- [WPF overview](https://learn.microsoft.com/dotnet/desktop/wpf/overview/)
- [XAML overview](https://learn.microsoft.com/dotnet/desktop/wpf/xaml/)
- [Data binding overview](https://learn.microsoft.com/dotnet/desktop/wpf/data/)
- [INotifyPropertyChanged](https://learn.microsoft.com/dotnet/api/system.componentmodel.inotifypropertychanged)
- [ObservableCollection(Of T)](https://learn.microsoft.com/dotnet/api/system.collections.objectmodel.observablecollection-1)
