# Chapter 002: .NET Runtime, SDK, and Visual Studio Setup

Before we write larger programs, we need tools that can create, build, and run Visual Basic projects. This chapter explains the difference between the .NET SDK and runtime, sets up a Visual Basic development environment, creates a first project from the command line, and gives you a checklist for diagnosing installation problems.

## Learning goals

By the end of this chapter, you can:

- explain the difference between an SDK, runtime, compiler, and IDE;
- install or verify .NET and Visual Studio tools on Windows;
- create and run a Visual Basic console project with `dotnet`;
- identify which SDKs and runtimes are installed;
- troubleshoot common “command not found” and template issues.

## 1. The tools and what each one does

| Tool | What it does | A simple analogy |
|---|---|---|
| .NET SDK | Includes developer tools and libraries used to create, build, and test .NET applications | A workshop with tools |
| Compiler | Checks source code and produces compiled output | A translator and checker |
| .NET runtime | Executes a compiled .NET application | The machine that runs the translated instructions |
| Visual Studio | IDE for editing, building, debugging, and managing projects | A workbench with an integrated control panel |
| Editor | Helps you edit source text; it may not include a compiler | A notebook for writing instructions |

If you install the SDK, you normally get the runtime components needed for development on that machine. If you only want to run some already-published applications, a runtime may be enough. For this course, install the SDK.

## 2. Choose a development setup

### Option A: Visual Studio on Windows

Visual Studio is the most direct option for this course, especially for the later Windows Forms and WPF chapters.

1. Download a current Visual Studio edition from Microsoft's official [Visual Studio downloads](https://visualstudio.microsoft.com/downloads/) page.
2. Open Visual Studio Installer and select the **.NET desktop development** workload.
3. Install or modify Visual Studio.
4. Start Visual Studio and choose **Create a new project**.
5. Search for `Console App`, select Visual Basic as the language, and continue.
6. If the Visual Basic Console App template is missing, open **Install more tools and features** and add the .NET desktop development workload.

The workload includes tooling for .NET console and desktop application development with Visual Basic. Microsoft keeps a current [workload component reference](https://learn.microsoft.com/visualstudio/install/workload-component-id-vs-community) listing what the workload contains. Component names and installer screens may change between Visual Studio versions, so follow the current installer UI.

### Option B: .NET SDK and a code editor

The .NET CLI can create and build Visual Basic console projects. Install the current SDK for your operating system from Microsoft's [.NET downloads](https://dotnet.microsoft.com/download) page. You can use any editor that handles plain text, though an editor with Visual Basic language support is more comfortable.

Visual Studio desktop project templates are Windows-oriented. The .NET CLI is a good way to learn the language and build console or library projects without requiring the full Visual Studio IDE. Check the target framework and operating-system support before starting a desktop UI project.

## 3. Verify the installation

Open a new terminal window after installation. Run:

```sh
dotnet --version
dotnet --info
dotnet --list-sdks
dotnet --list-runtimes
```

What they tell you:

- `dotnet --version` prints the SDK selected for the current directory.
- `dotnet --info` prints detailed information about the SDK installation and environment.
- `dotnet --list-sdks` lists installed SDK versions.
- `dotnet --list-runtimes` lists installed runtimes.

If `dotnet --version` prints a number, the command is available. If the command is not recognized, the SDK may be missing, or the terminal may not have refreshed its `PATH` after installation. Close and reopen the terminal. If it still fails, use the official installation troubleshooting information rather than copying a random executable into a system folder.

An SDK version is not the same as the target framework of a project. A machine may have several SDKs, and a project file selects a target framework. Later chapters explain project files. Avoid hard-coding a version from an old tutorial; select a supported target that your installed tools and course environment support.

## 4. Create a Visual Basic console project from the CLI

The `dotnet new` command creates a project from an installed template. The language option for Visual Basic is `VB`.

```sh
dotnet new console --language VB --output HelloVisualBasic
cd HelloVisualBasic
dotnet run
```

On PowerShell, these commands also work as separate commands. The `--output` option creates the project in the named folder. `dotnet run` builds the project when needed and then runs it. You should see a starter greeting or other template output depending on the SDK template version.

To see the generated source and project file, run:

```sh
Get-ChildItem
Get-Content Program.vb
Get-Content HelloVisualBasic.vbproj
```

If the generated source filename differs in a future template, look for a `.vb` file in the folder. Chapter 003 will build and customize a program step by step; Chapter 004 explains the project files and the build process.

## 5. Create the same project in Visual Studio

In Visual Studio:

1. Choose **Create a new project**.
2. Filter by **Visual Basic** and **Console**.
3. Select the Visual Basic Console App template.
4. Choose a clear project name, such as `HelloVisualBasic`.
5. Select a target framework supported by the installed Visual Studio and SDK.
6. Create the project and press **Ctrl+F5** to run without debugging, or **F5** to run with the debugger.

You may see generated code that differs slightly from older book examples. Template style changes do not necessarily mean the language has changed. Focus on the statements, types, and project configuration that the chapter is teaching.

## 6. Common setup problems

### `dotnet` is not recognized

Close and reopen the terminal. Then run `dotnet --info`. If it still fails, confirm that the SDK—not only a runtime—was installed, and follow the Microsoft installer instructions for your operating system.

### Visual Studio does not show a Visual Basic template

Open Visual Studio Installer, choose **Modify**, and install the .NET desktop development workload. Restart Visual Studio and search again with the language filter set to Visual Basic.

### The project builds on one computer but not another

Compare the SDK lists and the project target framework. The other computer may not have the required targeting pack or SDK. Use the error message to identify the missing component; do not assume that installing the newest runtime alone supplies every SDK or targeting pack.

### Visual Studio and `dotnet` appear to use different versions

The CLI can select an SDK based on the current directory, including a `global.json` file. Visual Studio can also have its own supported SDK selection rules. Run `dotnet --info` in the project folder and inspect project settings before changing versions.

## 7. Keep your practice projects organized

Create a dedicated folder for exercises, for example:

```text
VBPractice/
├── HelloVisualBasic/
├── NumberExercises/
└── MiniProjects/
```

Keep each project in its own directory. Avoid naming your project `System`, `Console`, or `String`, because those names can conflict with familiar .NET types and make examples harder to understand. Use readable names with letters and numbers, such as `GradeCalculator` or `ContactList`.

## Exercises

### Exercise 1: Identify the right tool

You have VB source code and want to compile it into an application. Which tool group do you need to install: only the .NET runtime, or the .NET SDK? Explain why.

### Exercise 2: Read the version information

Run `dotnet --version` and `dotnet --list-sdks`. What is the difference between the first result and the list?

### Exercise 3: Create a project

Use `dotnet new console --language VB --output SetupPractice` to create a project. Then run it with `dotnet run`. Write down the output and the names of the `.vb` and `.vbproj` files you see.

### Exercise 4: Fix a missing template

Visual Studio is installed, but the Visual Basic Console App template does not appear. What is the first setup item you should check?

## Answers

### Answer 1

Install the .NET SDK. The runtime executes applications that are already built; the SDK includes the developer tooling needed to create and compile a project.

### Answer 2

`dotnet --version` reports the SDK selected in the current directory. `dotnet --list-sdks` lists all SDK versions installed on the machine. The selected version can be affected by a `global.json` file.

### Answer 3

The generated template output can vary by SDK version, so record exactly what your installed template prints. The project should contain at least a `.vbproj` project file and a `.vb` source file. `dotnet run` builds and runs the project.

### Answer 4

Check that the **.NET desktop development** workload is installed in Visual Studio Installer. Then restart Visual Studio and search again with Visual Basic selected as the language.

## Challenge: verify your complete setup

Create a project called `SetupCheck` and make a small change so it prints your first name and the installed SDK version. Run it from the terminal and from Visual Studio if both are installed. Record which tools you used and what was different between the two workflows.

### Sample solution

Create the project and inspect the generated code. Add a string variable and print it. You can retrieve an SDK version from a terminal command, but for a beginner exercise it is simplest to run `dotnet --version` separately and paste that non-secret version text into a variable:

```vb
Module Program
    Sub Main()
        Dim firstName As String = "Sam"
        Dim sdkVersion As String = "10.0.100" ' Replace with the value from dotnet --version.

        Console.WriteLine($"Hello, {firstName}!")
        Console.WriteLine($"The SDK I checked is {sdkVersion}.")
    End Sub
End Module
```

The version shown above is an example only; use the SDK version installed on your own computer. Running through the CLI uses the terminal and project folder; Visual Studio provides menus, editor help, and a debugger around the same buildable project.

## Key takeaways

- Install the .NET SDK for development; the runtime alone is mainly for running already-built apps.
- Visual Studio's .NET desktop development workload includes Visual Basic console and Windows desktop tooling.
- `dotnet --info`, `dotnet --list-sdks`, and `dotnet --list-runtimes` help diagnose setup.
- `dotnet new console --language VB` creates a Visual Basic console project from the CLI.
- SDK version, runtime version, and project target framework are related but distinct.

## Official references

- [Install .NET on Windows](https://learn.microsoft.com/dotnet/core/install/windows)
- [Visual Studio .NET desktop development workload](https://learn.microsoft.com/visualstudio/install/workload-component-id-vs-community)
- [Create simple Visual Basic console apps in Visual Studio](https://learn.microsoft.com/visualstudio/get-started/visual-basic/tutorial-console)
- [`dotnet` command reference](https://learn.microsoft.com/dotnet/core/tools/dotnet)
- [`dotnet new` command reference](https://learn.microsoft.com/dotnet/core/tools/dotnet-new)
- [Detect installed .NET versions](https://learn.microsoft.com/dotnet/core/install/how-to-detect-installed-versions)
