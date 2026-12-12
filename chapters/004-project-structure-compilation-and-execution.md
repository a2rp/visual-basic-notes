# Chapter 004: Project Structure, Compilation, and Execution

A Visual Basic project is more than a `.vb` file. The project file tells the build system what kind of application to create and which .NET framework it targets. The SDK reads that project, restores dependencies, compiles the source, and places generated files into output folders. Understanding this flow makes build errors easier to diagnose and helps you avoid editing generated files by mistake.

## Learning goals

After this chapter, you will be able to identify common files in an SDK-style Visual Basic project, explain restore/build/run, read basic project settings, distinguish source from generated output, and use a small set of CLI commands with confidence.

## 1. A typical project folder

A simple console application may look like this:

```text
HelloVisualBasic/
├── HelloVisualBasic.vbproj
├── Program.vb
├── bin/
└── obj/
```

The exact source file names can differ between template versions. A project with more code may contain multiple `.vb` files, a solution file, tests, assets, or configuration files.

- **`.vb` source file:** code that you write and maintain.
- **`.vbproj` project file:** XML build settings for one project.
- **`.sln` solution file:** groups multiple related projects for an IDE or build workflow.
- **`bin/`:** commonly contains final build output.
- **`obj/`:** commonly contains intermediate files used during the build.
- **`packages.lock.json` or other lock files:** may record dependency resolution when a project uses that package-management mode.

Do not edit files under `bin` or `obj` to fix source code. Those files are generated and can be recreated on the next build. Keep your source in `.vb` files and settings in the project or solution files.

## 2. Read an SDK-style Visual Basic project

A minimal SDK-style `.vbproj` can look similar to this:

```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <OutputType>Exe</OutputType>
    <RootNamespace>HelloVisualBasic</RootNamespace>
    <TargetFramework>net10.0</TargetFramework>
    <OptionStrict>On</OptionStrict>
  </PropertyGroup>
</Project>
```

This is an illustrative project file. Use a target framework supported by the SDK and tools installed for your project; do not change a working project to `net10.0` unless that framework is installed and appropriate. The main properties shown mean:

- `Project Sdk="Microsoft.NET.Sdk"` uses the standard .NET SDK build targets.
- `OutputType` set to `Exe` means the project builds an executable application.
- `RootNamespace` sets a default namespace for code in the project.
- `TargetFramework` selects the target .NET platform API surface.
- `OptionStrict` controls compiler behavior around implicit conversions.

The modern SDK-style format is concise because the SDK supplies many defaults and imports build targets automatically. The [project SDK overview](https://learn.microsoft.com/dotnet/core/project-sdk/overview) explains this model. You do not need to learn every MSBuild property to write a console app. Change one setting at a time and understand the effect.

## 3. Restore, build, run, and clean

These terms describe different steps:

1. **Restore** resolves packages that the project depends on.
2. **Build** compiles source files and produces output.
3. **Run** starts the application. The CLI often builds first if needed.
4. **Clean** removes previous build output so a later build can start fresh.

Try these commands from the directory containing the `.vbproj` file:

```powershell
dotnet restore
dotnet build
dotnet run
dotnet clean
```

For a small project without external packages, restore may finish quickly and report that dependencies are already available. `dotnet build` should report success if the source compiles. `dotnet run` builds when necessary and then launches the app. `dotnet clean` removes build outputs; it does not delete your source files.

You can specify a project path when your terminal is in a different folder:

```powershell
dotnet build .\HelloVisualBasic\HelloVisualBasic.vbproj
dotnet run --project .\HelloVisualBasic\HelloVisualBasic.vbproj
```

### Worked example: trace one build from source to output

Suppose `Program.vb` contains `Console.WriteLine("Hello")` and the project file targets a framework installed on your machine. Run `dotnet build` from the project directory. The SDK reads the `.vbproj`, restores any needed packages, compiles `Program.vb`, and places the generated application files beneath a framework-specific folder in `bin/Debug/`. Then run `dotnet run`; the program starts and prints `Hello`. If you change the source to print `Hello, Mina!`, build and run again. You should see the new text because the source was recompiled. Editing a file under `bin/` would not be a reliable way to make that change: the next build can replace generated output from the source project.

Try the same sequence with `dotnet clean`, then `dotnet build` and `dotnet run`. Cleaning removes prior output; it does not remove `Program.vb` or the project file. If a build fails, read the first compiler error, correct the source or project setting it identifies, and build again.

The `--project` option helps avoid accidentally building a different project when a folder contains a solution and several project files.

## 4. What happens during a build?

At a beginner level, a build performs these tasks:

```text
read project settings
      ↓
restore required packages
      ↓
compile .vb source files and references
      ↓
write output and intermediate files
```

The compiler checks syntax and types, then creates compiled output. Build tools may also run analyzers or other configured checks. If the build fails, read the first useful error and its file/line location. A later error may be a consequence of the first issue.

By default, common SDK layouts put output under a path like `bin/Debug/<target-framework>/` and intermediates under `obj/`. Configuration and newer artifact-layout settings can change these paths. Look at the actual build output rather than assuming every project uses exactly the same directory structure.

## 5. Debug and Release configurations

Projects commonly use two build configurations:

- **Debug:** intended for development and debugging. It often retains extra information useful to the debugger.
- **Release:** intended for a distributable or production build, with settings appropriate to that workflow.

You can select a configuration with the CLI:

```powershell
dotnet build --configuration Debug
dotnet build --configuration Release
```

Do not assume Release builds always run faster or that Debug builds are incorrect. The configurations can differ in optimization, symbols, and project-specific settings. Test the Release build before publishing, especially if configuration changes affect behavior.

## 6. Source files and namespaces

Each `.vb` file contains source code. A basic console program may put its entry point in a module:

```vb
Namespace StudyApp
    Module Program
        Sub Main()
            Console.WriteLine("The application started.")
        End Sub
    End Module
End Namespace
```

Namespaces help organize types and avoid naming collisions. The project file can set a root namespace, and source files can declare their own `Namespace` blocks. If the same namespace is applied both through project defaults and source declarations, the full namespace may include both pieces. For now, follow the generated template and avoid adding namespaces until the project structure is clear. Chapter 016 covers scope and modules; later OOP chapters explain namespaces and types in more depth.

## 7. Generated files and version control

Build output is reproducible, so generated `bin` and `obj` folders are normally excluded from Git. Visual Studio templates typically create a `.gitignore` for .NET projects. If you create a project manually, a `.gitignore` should prevent temporary build files, IDE-local settings, and secrets from being committed.

Before committing a change, inspect the file list and diff. Commit project files and source code; do not commit private environment values, personal IDE state, or compiled output unless a specific distribution workflow requires it. A project should generally be rebuildable from the tracked source and its declared dependencies.

## 8. A practical build loop

When developing, use this simple loop:

```powershell
dotnet build
dotnet run
```

If compilation fails:

1. Read the first error message.
2. Open the named source file and inspect the referenced line and nearby lines.
3. Check spelling, quotes, parentheses, block endings, and data types.
4. Make one correction.
5. Build again.

If the application compiles but the result is wrong, the problem is likely in program logic or input assumptions. Add a temporary output statement or use the debugger to inspect a value. Avoid changing the target framework, SDK version, and code at the same time; otherwise you will not know which change caused the result.

## Exercises

### Exercise 1: Identify project parts

Which file typically contains Visual Basic source code: `.vbproj` or `.vb`? Which file describes project build settings?

### Exercise 2: Choose a command

You want to compile the project without starting it. Which command should you run?

### Exercise 3: Generated output

Your build creates files in `bin` and `obj`. Should you edit those files to fix a typo in the program? Explain.

### Exercise 4: Build configuration

Which configuration is commonly used for development with debugging support, and which is commonly prepared for publishing?

### Exercise 5: Multiple projects

Your repository has two project files. How can you tell `dotnet build` exactly which project to build?

## Answers

### Answer 1

`.vb` files contain Visual Basic source code. `.vbproj` is the project file that describes settings such as target framework, output type, and compiler options.

### Answer 2

Run `dotnet build`. It compiles the project and reports success or errors without launching the application.

### Answer 3

No. `bin` and `obj` usually contain generated output. Fix the original `.vb` source or project setting, then rebuild; generated files will be recreated.

### Answer 4

Debug is commonly used during development and debugging. Release is commonly prepared for publishing. Confirm the actual project settings because projects can customize both configurations.

### Answer 5

Pass the project path, such as `dotnet build .\Apps\Calculator\Calculator.vbproj`, or run the command from the folder containing only the intended project.

## Challenge: inspect and explain a build

Create a console project, build it in Debug and Release configurations, and inspect the output directories. Write down which files appear in `bin` and `obj`, then run `dotnet clean` and verify what was removed. Do not delete your source file.

### Sample solution

```powershell
dotnet new console --language VB --output BuildLab
Set-Location BuildLab
dotnet build --configuration Debug
Get-ChildItem -Recurse bin
Get-ChildItem -Recurse obj
dotnet build --configuration Release
dotnet clean
Get-ChildItem
```

The build creates executable output and intermediate files in the project's configured locations. A clean removes build products from previous configurations but leaves the `.vb` source and `.vbproj` project file. Exact filenames and folders vary by SDK and target framework; explain what your own project generated rather than expecting a hard-coded list.

## Key takeaways

- A `.vb` file is source; a `.vbproj` file describes a project.
- Restore resolves dependencies, build compiles, run starts the app, and clean removes generated build output.
- `dotnet run` can build first; use `dotnet build` when you only want a compilation check.
- `bin` and `obj` contain generated output and should not be manually edited.
- Debug and Release are configurations, not different programming languages.

## Official references

- [.NET project SDK overview](https://learn.microsoft.com/dotnet/core/project-sdk/overview)
- [Target frameworks in SDK-style projects](https://learn.microsoft.com/dotnet/standard/frameworks)
- [`dotnet build`](https://learn.microsoft.com/dotnet/core/tools/dotnet-build)
- [`dotnet run`](https://learn.microsoft.com/dotnet/core/tools/dotnet-run)
- [`dotnet clean`](https://learn.microsoft.com/dotnet/core/tools/dotnet-clean)
- [Artifacts output layout](https://learn.microsoft.com/dotnet/core/sdk/artifacts-output)
