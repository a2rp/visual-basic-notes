# Chapter 001: Visual Basic Today — VB.NET and Legacy VB6

Welcome to Visual Basic. These notes teach **Visual Basic .NET**, Microsoft's approachable programming language for building applications on the .NET platform. You will learn the language from the beginning, practice with small programs, and eventually build larger console and Windows desktop projects.

Before writing code, it helps to clear up a naming issue. “Visual Basic” can refer to more than one generation of technology. Visual Basic .NET (VB.NET) is the language used with modern .NET. Visual Basic 6 (VB6) is an older, separate development platform. Their syntax has similarities, but their project systems, libraries, runtime, and application models differ. This course focuses on VB.NET unless a section explicitly says it is discussing VB6.

## What is a programming language?

A programming language lets us describe instructions for a computer in a structured way. A program receives input, performs work, and may produce output or save information.

For example, a simple program might:

1. Ask for a person's name.
2. Read the text they typed.
3. Create a greeting.
4. Display the greeting on the screen.

Visual Basic lets us express that kind of task with readable statements:

```vb
Option Strict On

Module Program
    Sub Main()
        Console.Write("What is your name? ")
        Dim name As String = Console.ReadLine()
        Console.WriteLine($"Hello, {name}!")
    End Sub
End Module
```

The syntax uses words such as `Module`, `Sub`, `Dim`, `String`, and `Console.WriteLine`. A compiler checks the source code and turns it into instructions the .NET runtime can execute. You will learn to create and run this project in Chapters 002 and 003.

## What does “.NET” mean?

.NET is a developer platform. It provides a runtime, libraries, tools, and project formats. Visual Basic is one language that can use those .NET libraries. For example, the `String` type and `Console` class are part of the .NET ecosystem rather than isolated features that only exist in Visual Basic.

Keep these terms separate:

- **Visual Basic language:** the rules and keywords used to write `.vb` source files.
- **Compiler:** checks Visual Basic source code and produces compiled output.
- **.NET SDK:** developer tools for creating, building, and testing .NET projects.
- **.NET runtime:** executes a compiled application.
- **Visual Studio:** an IDE that can edit, build, debug, and manage Visual Basic projects.
- **Application:** the program you create, such as a console utility or desktop app.

An IDE can make programming easier, but the language is not the IDE. You can use Visual Studio, or use the .NET CLI with an editor for many project types. Windows desktop application workflows are most directly supported by Visual Studio on Windows.

## Visual Basic .NET and VB6 are not the same platform

VB.NET evolved from the Visual Basic family, so some code may look familiar to a VB6 programmer. Both use readable keywords and `End` statements. However, VB.NET runs on .NET and uses .NET types, libraries, project formats, and runtime behavior. VB6 uses its own older runtime and project model.

Here is an illustrative syntax comparison. The VB6 snippet is included only to recognize legacy code; do not use it as the project template for this course.

```vb
' Visual Basic .NET (the focus of this course)
Module Program
    Sub Main()
        Console.WriteLine("Hello from VB.NET")
    End Sub
End Module
```

```vb
' Visual Basic 6 style (legacy example only)
Private Sub Form_Load()
    MsgBox "Hello from VB6"
End Sub
```

These snippets share a `Sub` keyword but use different application models and APIs. A form event in VB6 is not simply a modern .NET `Sub Main`, and a VB6 project cannot be assumed to compile as a VB.NET project after changing its file extension. Existing applications may need a planned migration that considers COM components, third-party libraries, user interface behavior, and data access.

Microsoft has a separate [Visual Basic 6 support announcement](https://learn.microsoft.com/en-us/lifecycle/announcements/visual-basic-6-support-announcement). That legacy lifecycle information should not be confused with the Visual Basic .NET language strategy.

## What can you build with Visual Basic .NET?

Visual Basic is used in many existing business applications and continues to work with core .NET scenarios. Common learning and maintenance contexts include:

- console utilities that automate a task or process a file;
- class libraries that provide reusable .NET functionality;
- Windows Forms desktop applications;
- WPF desktop applications;
- applications that interact with databases or APIs;
- maintenance and extension of existing Visual Basic codebases.

The right target depends on your project. Microsoft's published [Visual Basic language strategy](https://learn.microsoft.com/dotnet/visual-basic/getting-started/strategy) describes Visual Basic as a straightforward language with a stable design. It says the .NET team will continue to support the core language and Visual Studio experience, while generally taking a consumption-only approach to new .NET features and not extending the language to new workloads. In beginner terms, Visual Basic remains useful for learning, maintaining existing projects, and building supported applications, but it is not the best choice for every brand-new framework or workload. Check the current strategy when making a long-term technology decision.

## A first look at the language

Visual Basic code often reads like a sequence of clear instructions. A `Sub` defines a procedure that performs work. `Console.WriteLine` prints a line. `Dim` declares a variable.

```vb
Option Strict On

Module Program
    Sub Main()
        Dim productName As String = "Notebook"
        Dim quantity As Integer = 3

        Console.WriteLine($"Product: {productName}")
        Console.WriteLine($"Quantity: {quantity}")
    End Sub
End Module
```

Line by line:

1. `Option Strict On` asks the compiler to reject many unsafe implicit conversions. It helps beginners notice type mistakes instead of allowing them to hide.
2. `Module Program` groups related code in a module named `Program`.
3. `Sub Main()` marks the starting procedure for this traditional console-app example.
4. `Dim productName As String` declares a variable that stores text.
5. `Dim quantity As Integer` declares a variable that stores a whole number.
6. `$"...{value}..."` is string interpolation: the expression inside braces is placed into the text.
7. Each block ends with a matching `End` statement.

You do not need to memorize every keyword yet. The next chapters help you install the tools, create a project, and build confidence with syntax and data types.

## What beginners usually find comfortable

Visual Basic has explicit block endings such as `End If`, `Next`, `End Sub`, and `End Class`. This can make the shape of a program easier to read when you are learning. The language also integrates with .NET libraries and Visual Studio features such as IntelliSense and debugging.

Readable syntax does not mean a program is automatically correct. You still need to choose good data types, validate input, handle errors, protect secrets, and test behavior. A line can be easy to read and still contain a logic bug.

## A simple mental model for running code

When you run a VB.NET project, the broad process is:

```text
Visual Basic source files (.vb)
             ↓ compiler
compiled .NET application
             ↓ .NET runtime
computer executes the application
```

The IDE or CLI coordinates several steps: it locates the project, restores dependencies if needed, compiles files, and starts the program. If there is a syntax error, the build usually stops and reports a location. If the program builds but produces the wrong result, the issue is likely in logic or input assumptions rather than compilation.

## How to use these notes

Read chapters in order and type the examples into a small project. Change one value at a time and predict the output before running it. If an example does not compile, read the first compiler error and compare the opening and closing keywords. Save your work in a separate practice folder so you can experiment without damaging a working solution.

All exercises include answers later in the same chapter. Try them before revealing the answer. Sample solutions show one clear approach; they are not the only possible approach.

## Exercises

### Exercise 1: Name the parts

In the code below, identify the procedure, the text value, and the statement that displays output.

```vb
Module Program
    Sub Main()
        Dim message As String = "Welcome"
        Console.WriteLine(message)
    End Sub
End Module
```

### Exercise 2: Choose the right environment

You found an old desktop application written in VB6. Should you open it as a modern .NET console project and expect it to compile without changes? Explain briefly.

### Exercise 3: Match the terms

Match each item to its job:

- .NET SDK
- .NET runtime
- Visual Basic compiler
- Visual Studio

Jobs:

- A. Executes a compiled application.
- B. An IDE for editing, building, and debugging projects.
- C. Developer tools used to create and build .NET projects.
- D. Translates and checks Visual Basic source code during a build.

## Answers

### Answer 1

- The procedure is `Main`, between `Sub Main()` and `End Sub`.
- The text value is stored in `message` and equals `"Welcome"`.
- `Console.WriteLine(message)` displays the value.

### Answer 2

No. VB6 and VB.NET use different runtimes, project models, APIs, and application frameworks. A legacy project may need a migration plan rather than a simple project-template change.

### Answer 3

- .NET SDK → C
- .NET runtime → A
- Visual Basic compiler → D
- Visual Studio → B

## Challenge: explain a program to a beginner

Write a short explanation of this program in your own words. Mention what data it stores and what appears on screen.

```vb
Module Program
    Sub Main()
        Dim learnerName As String = "Sam"
        Console.WriteLine($"Welcome to Visual Basic, {learnerName}!")
    End Sub
End Module
```

### Sample solution

The program starts in the `Main` procedure. It stores the text `Sam` in a variable named `learnerName`. The `Console.WriteLine` statement prints a welcome message, and string interpolation inserts the variable's value into the sentence. The displayed line is:

```text
Welcome to Visual Basic, Sam!
```

## Key takeaways

- This course teaches Visual Basic .NET on the .NET platform.
- VB6 is a separate legacy platform; similar-looking syntax does not make projects interchangeable.
- The language, compiler, SDK, runtime, IDE, and application are different parts of the development process.
- Visual Basic has a stable design and supported core scenarios; verify the current language strategy before choosing it for a new workload.
- The best way to learn is to type, run, modify, and explain small examples.

## Official references

- [Visual Basic documentation](https://learn.microsoft.com/dotnet/visual-basic/)
- [Get started with Visual Basic](https://learn.microsoft.com/dotnet/visual-basic/getting-started/)
- [Visual Basic language strategy](https://learn.microsoft.com/dotnet/visual-basic/getting-started/strategy)
- [Visual Basic 6 support announcement](https://learn.microsoft.com/en-us/lifecycle/announcements/visual-basic-6-support-announcement)
- [Visual Basic language reference](https://learn.microsoft.com/dotnet/visual-basic/language-reference/)
