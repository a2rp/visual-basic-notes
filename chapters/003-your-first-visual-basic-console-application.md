# Chapter 003: Your First Visual Basic Console Application

In this chapter, you will create a small program that asks for a name, reads the answer, and prints a greeting. You will run it from the .NET CLI, understand its parts, modify it safely, and practice the basic edit-build-run loop.

## Learning goals

By the end, you can create a Visual Basic console project, identify its source file and project file, run it, read from the keyboard, print formatted output, and make a small change without losing track of how the program starts.

## 1. Create a project

Open PowerShell or another terminal and move to a folder where you keep practice projects. Create a new Visual Basic console app:

```powershell
dotnet new console --language VB --output FirstConsoleApp
Set-Location FirstConsoleApp
dotnet run
```

`dotnet new` asks the template engine to create a project. `--language VB` selects Visual Basic for a template that supports it. `--output` names the project folder. `Set-Location` enters that folder, and `dotnet run` builds and starts the app. The first run may take longer because the SDK restores packages and prepares build files.

The template may print a starter message. You can also create the same project in Visual Studio by selecting **Create a new project**, filtering for **Visual Basic** and **Console**, and choosing **Console App**. The main concepts in this chapter are the same either way.

## 2. Find the source code

List the folder contents:

```powershell
Get-ChildItem
```

You should see a Visual Basic source file ending in `.vb` and a project file ending in `.vbproj`. The source file contains the program statements. The project file contains build information, such as the target framework and project settings. Chapter 004 explains this structure in more detail.

Open the `.vb` file in your editor. A simple console program can look like this:

```vb
Option Strict On

Module Program
    Sub Main()
        Console.WriteLine("Hello, World!")
    End Sub
End Module
```

If the template generated slightly different code, that is okay. Replace the contents of the source file with this example or adapt the body inside the generated `Main` procedure. Keep only one program entry point.

## 3. Understand the basic program shape

- `Option Strict On` asks the compiler to catch many unsafe implicit conversions.
- `Module Program` declares a module called `Program`.
- `Sub Main()` is a procedure and the starting point for this traditional console application.
- `Console.WriteLine(...)` writes text and then moves to a new line.
- `End Sub` closes the procedure; `End Module` closes the module.

Visual Basic is generally case-insensitive for identifiers, so `Console` and `console` refer to the same name. Use the conventional capitalization anyway: it matches documentation and makes code easier to scan.

## 4. Read input and print a response

Replace the `Main` procedure body with the following:

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("What is your name? ")
        Dim name As String = Console.ReadLine()

        Console.WriteLine($"Hello, {name}!")
        Console.WriteLine("Welcome to your first Visual Basic program.")
    End Sub
End Module
```

Run the program again:

```powershell
dotnet run
```

Example session:

```text
What is your name? Maya
Hello, Maya!
Welcome to your first Visual Basic program.
```

`Console.Write` displays a prompt without moving to the next line, so the user's response appears after it. `Console.ReadLine()` waits for a line of input and returns it as text. `Dim name As String` stores that text in a variable named `name`. The `$` before the quoted string enables interpolation: `{name}` is replaced with the variable's value.

At this point, assume the user types a non-empty name. Later chapters will teach you to validate input, handle empty answers, and safely convert text to numbers.

## 5. Make a small edit and repeat the loop

Change the message to include another detail:

```vb
Console.Write("What is your favorite subject? ")
Dim subject As String = Console.ReadLine()
Console.WriteLine($"{subject} is a great subject to explore.")
```

The basic development loop is:

1. Edit the source.
2. Save the file.
3. Build and run with `dotnet run`.
4. Read the output and any compiler errors.
5. Make a correction and repeat.

You do not need to run a separate `dotnet build` before every `dotnet run`; `dotnet run` builds when needed. Running `dotnet build` by itself is useful when you want to check compilation without starting the app.

## 6. Two common output methods

`Console.WriteLine` prints text followed by a line break. `Console.Write` prints text and keeps the cursor on the same line.

```vb
Console.Write("First name: ")
Console.WriteLine("Ava")
Console.WriteLine("Second line")
```

Output:

```text
First name: Ava
Second line
```

Use `Write` for prompts and `WriteLine` for complete messages. Both can display variables:

```vb
Dim city As String = "Toronto"
Console.WriteLine(city)
Console.WriteLine($"City: {city}")
```

String interpolation is useful when a sentence contains several values. It can also contain expressions, but keep the expression simple so the output remains easy to understand.

## 7. A beginner-friendly troubleshooting checklist

### The terminal says no project was found

Check that the terminal is inside the project folder. Run `Get-ChildItem` and make sure a `.vbproj` file is visible. Use `Set-Location FirstConsoleApp` to enter the folder.

### The app still shows the old message

Save the source file, confirm you edited the project copy, and run `dotnet run` again. If there are multiple source files or projects in the directory, confirm which project you are running.

### The compiler reports an error near `End Sub`

Look above the reported line. A missing quote, parenthesis, or `End If` can make the compiler point to a later line. Read the first error and inspect the preceding statements.

### The window closes immediately in Visual Studio

For a program launched outside a persistent terminal, its window can close after the program exits. Run it from the integrated terminal, use the IDE's console behavior, or temporarily add `Console.ReadLine()` at the end while practicing. Do not add pauses to every production program without a reason.

## Exercises

### Exercise 1: Predict the output

What does this program print after the user types `Nina`?

```vb
Console.Write("Name: ")
Dim name As String = Console.ReadLine()
Console.WriteLine($"Good morning, {name}.")
```

### Exercise 2: Choose `Write` or `WriteLine`

Which method is more useful for a prompt where the user's answer should appear on the same line: `Console.Write` or `Console.WriteLine`?

### Exercise 3: Create a two-question program

Ask the user for a name and a city, then print: `Hi, [name]. You are learning from [city].` Use meaningful variable names.

### Exercise 4: Locate project files

From inside your project directory, list the files and identify the `.vb` source file and `.vbproj` project file.

## Answers

### Answer 1

The prompt and result appear as:

```text
Name: Nina
Good morning, Nina.
```

The first line combines the prompt (which does not add a newline) and the typed input. `WriteLine` prints the greeting on the next line.

### Answer 2

`Console.Write` is the better choice because it leaves the cursor after the prompt on the same line. `WriteLine` moves to a new line immediately.

### Answer 3

```vb
Console.Write("What is your name? ")
Dim learnerName As String = Console.ReadLine()

Console.Write("Which city are you learning from? ")
Dim cityName As String = Console.ReadLine()

Console.WriteLine($"Hi, {learnerName}. You are learning from {cityName}.")
```

The program uses `String` for both answers because keyboard input from `ReadLine` is text.

### Answer 4

Use `Get-ChildItem` in PowerShell or `dir` in Command Prompt. The `.vb` file holds source code; the `.vbproj` file describes the project and build settings.

## Challenge: build a welcome card

Write a program that asks for a person's name, favorite hobby, and a goal for learning Visual Basic. Print a small welcome card with a heading and one line for each answer. Try to use both `Console.Write` and `Console.WriteLine` appropriately.

### Sample solution

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("Your name: ")
        Dim learnerName As String = Console.ReadLine()

        Console.Write("Favorite hobby: ")
        Dim hobby As String = Console.ReadLine()

        Console.Write("What do you want to build? ")
        Dim learningGoal As String = Console.ReadLine()

        Console.WriteLine()
        Console.WriteLine("=== Learning Card ===")
        Console.WriteLine($"Learner: {learnerName}")
        Console.WriteLine($"Hobby: {hobby}")
        Console.WriteLine($"Goal: {learningGoal}")
    End Sub
End Module
```

The sample assumes each answer is non-empty. Input validation will be introduced later. Your wording and variable names can differ as long as all three answers are read and displayed correctly.

## Key takeaways

- Create a project with a template, then run it with `dotnet run`.
- Source code lives in `.vb` files; project settings live in `.vbproj` files.
- `Console.ReadLine` reads a line of text, `Console.Write` prints without a newline, and `Console.WriteLine` prints with a newline.
- `Dim` declares a variable, and string interpolation places values inside readable messages.
- Save, run, read errors, and correct one thing at a time.

## Official references

- [Create a Visual Basic console app in Visual Studio](https://learn.microsoft.com/visualstudio/get-started/visual-basic/tutorial-console)
- [Create a .NET console app](https://learn.microsoft.com/dotnet/core/tutorials/with-visual-studio-code)
- [Visual Basic documentation](https://learn.microsoft.com/dotnet/visual-basic/)
- [`dotnet run` command](https://learn.microsoft.com/dotnet/core/tools/dotnet-run)
- [`dotnet new` command](https://learn.microsoft.com/dotnet/core/tools/dotnet-new)
