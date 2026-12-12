# Chapter 030: Asynchronous Programming with Tasks and Await

An application often waits for disk, network, or database work. If a user interface blocks during that wait, it can appear frozen. Asynchronous programming lets a method pause without occupying the calling thread, then continue when the operation completes. It improves responsiveness, but it does not automatically make CPU work faster.

## Learning goals

You will understand `Task` and `Task(Of T)`, write `Async` procedures with `Await`, handle errors and cancellation, run independent work concurrently, and avoid common mistakes such as blocking on a task.

## 1. What a Task represents

A `Task` represents an operation that may complete in the future. `Task(Of T)` represents an operation that will eventually produce a value of type `T`:

```vb
Async Function LoadNameAsync() As Task(Of String)
    Await Task.Delay(500)
    Return "Asha"
End Function
```

`Task.Delay` is a simple asynchronous wait. It does not block a thread for the duration. In a real program, an asynchronous file, web, or database API performs useful I/O while the method is paused.

An `Async` method usually returns `Task` or `Task(Of T)`. Avoid `Async Sub` except for event handlers that require a `Sub` signature. A caller cannot await an `Async Sub`, making error and completion handling harder.

## 2. `Await` pauses and resumes

When an async method reaches `Await`, it returns control to its caller while the awaited operation is incomplete. When the operation finishes, execution resumes after the `Await`:

```vb
Async Function GetGreetingAsync() As Task(Of String)
    Dim name As String = Await LoadNameAsync()
    Return $"Hello, {name}!"
End Function
```

`Await` does not necessarily create a new thread. It provides a non-blocking way to compose operations. In UI applications, the method may resume on the UI context so it can safely update controls; in server and library code, context behavior depends on the environment and framework.

## 3. Await asynchronous I/O

Prefer an API’s asynchronous I/O method when available:

```vb
Dim text As String = Await File.ReadAllTextAsync(path)
```

This lets the application do other work while the operating system reads data. Calling `Task.Run` around an already asynchronous I/O API wastes a thread. `Task.Run` can be appropriate for CPU-intensive work that would otherwise monopolize a UI thread, but it is not a universal wrapper for every call.

Async does not mean “run everything in parallel.” If operation B depends on the result of operation A, await A before starting B. Independent operations can often run concurrently.

## 4. Start independent work and await together

`Task.WhenAll` waits for several tasks to complete:

```vb
Dim profileTask As Task(Of String) = LoadProfileAsync()
Dim settingsTask As Task(Of String) = LoadSettingsAsync()

Await Task.WhenAll(profileTask, settingsTask)
Dim profile As String = Await profileTask
Dim settings As String = Await settingsTask
```

Start both operations before awaiting either one when they are independent. This can reduce total waiting time. Do not start unlimited tasks; bound concurrency when processing many items to protect the service and system resources.

`Task.WhenAny` is useful when the first of several operations matters, such as a timeout race. A timeout does not necessarily cancel the underlying operation; cancellation must be requested separately if supported.

## 5. Exceptions in asynchronous methods

An exception thrown before or after an `Await` is represented by the returned task. When you await that task, the exception is rethrown at the await site:

```vb
Try
    Dim contents As String = Await File.ReadAllTextAsync(path)
    Console.WriteLine(contents)
Catch ex As IOException
    Console.WriteLine("Could not read the file.")
End Try
```

Handle errors where recovery or user communication is possible. Do not fire and forget tasks whose errors are never observed. If work truly runs in the background, retain the task, log and report failures through a defined mechanism, and ensure the application manages shutdown.

## 6. Cancellation with CancellationToken

Cancellation is cooperative. A caller passes a `CancellationToken`, and the operation checks or honors it:

```vb
Async Function WaitForWorkAsync(token As CancellationToken) As Task
    Await Task.Delay(1000, token)
End Function
```

Use `CancellationTokenSource` to request cancellation:

```vb
Using source As New CancellationTokenSource()
    source.CancelAfter(TimeSpan.FromSeconds(2))
    Await WaitForWorkAsync(source.Token)
End Using
```

An operation may throw `OperationCanceledException` or a derived cancellation exception. Treat expected cancellation differently from a system failure. Pass tokens through layers rather than creating unrelated tokens deep inside a method.

## 7. Avoid blocking on asynchronous work

Do not use `.Result` or `.Wait()` in ordinary application code to retrieve an asynchronous result. Blocking can deadlock a UI thread and wastes a thread while waiting:

```vb
' Avoid: Dim result As String = GetGreetingAsync().Result
Dim result As String = Await GetGreetingAsync()
```

Use `Await` all the way through the call chain. Modern VB supports an asynchronous entry point in supported SDK templates, for example `Async Function Main() As Task`. If a legacy entry point cannot be asynchronous, make a small boundary that awaits the work rather than spreading blocking calls throughout the app.

## 8. CPU work and responsiveness

For CPU-intensive work such as a large calculation, `Task.Run` can move work to a thread-pool thread in a desktop application so the UI remains responsive:

```vb
Dim result As Integer = Await Task.Run(Function() CalculateLargeResult())
```

This does not reduce the calculation itself and can add scheduling overhead. For server code, CPU-bound parallelism has different resource implications. Measure first, and use cancellation or progress reporting for long-running work. Keep shared state safe when multiple tasks can access it.

## Complete example: asynchronous read

```vb
Option Strict On
Imports System.IO
Imports System.Threading.Tasks

Module Program
    Async Function ReadSummaryAsync(path As String) As Task(Of String)
        If String.IsNullOrWhiteSpace(path) Then
            Throw New ArgumentException("Path is required.", NameOf(path))
        End If
        Dim text As String = Await File.ReadAllTextAsync(path)
        Return $"Loaded {text.Length} characters."
    End Function

    Async Function Main() As Task
        Try
            Dim summary As String = Await ReadSummaryAsync("notes.txt")
            Console.WriteLine(summary)
        Catch ex As FileNotFoundException
            Console.WriteLine("The notes file was not found.")
        Catch ex As IOException
            Console.WriteLine("The notes file could not be read.")
        End Try
    End Function
End Module
```

The exact asynchronous `Main` support depends on the Visual Basic SDK and target. If the project template uses a different entry point, keep the async call chain and adapt only the startup wiring.

## Exercises

1. What does `Task(Of String)` represent?
2. Does `Await` always create a new thread?
3. Why should independent I/O tasks be started before awaiting them one by one?
4. Why is `.Result` risky on a UI thread?
5. How does a `CancellationToken` stop an operation?
6. When might `Task.Run` be appropriate?

### Exercise answers

1. An operation that completes in the future with a `String` result.
2. No. It asynchronously waits and resumes; an awaited API may or may not use another thread.
3. Starting both first allows them to make progress concurrently, reducing total wait when neither depends on the other.
4. It blocks the UI thread and can deadlock when the async continuation needs that thread.
5. It requests cooperative cancellation; the operation or API must observe the token.
6. For CPU-bound work that would otherwise block a UI thread, after measuring and considering cancellation and resource use.

## Challenge: fetch two pieces of information

Write two async functions that each delay briefly and return a string. Start both before awaiting, use `Task.WhenAll`, and print both results. Catch cancellation separately from other failures.

### Sample solution

```vb
Option Strict On
Imports System.Threading
Imports System.Threading.Tasks

Module Program
    Async Function LoadWeatherAsync(token As CancellationToken) As Task(Of String)
        Await Task.Delay(300, token)
        Return "Sunny"
    End Function

    Async Function LoadPlanAsync(token As CancellationToken) As Task(Of String)
        Await Task.Delay(300, token)
        Return "Bring water"
    End Function

    Async Function Main() As Task
        Using source As New CancellationTokenSource(TimeSpan.FromSeconds(2))
            Try
                Dim weatherTask As Task(Of String) = LoadWeatherAsync(source.Token)
                Dim planTask As Task(Of String) = LoadPlanAsync(source.Token)
                Await Task.WhenAll(weatherTask, planTask)
                Console.WriteLine(Await weatherTask)
                Console.WriteLine(Await planTask)
            Catch ex As OperationCanceledException
                Console.WriteLine("The operation was cancelled.")
            Catch ex As Exception
                Console.WriteLine("An unexpected operation failed.")
            End Try
        End Using
    End Function
End Module
```

The broad final catch is appropriate only at a top-level example boundary where the program has no higher recovery layer; production logging should record safe diagnostic details. In real code, catch expected failure types as specifically as possible.

## Key takeaways

- Async methods return `Task` or `Task(Of T)` and use `Await` to compose asynchronous operations.
- Awaiting I/O does not inherently create a thread or make CPU work faster.
- Start independent operations before awaiting them together with `Task.WhenAll`.
- Await tasks so errors are observed; avoid `.Wait()` and `.Result` in normal application flows.
- Cancellation is cooperative and should be passed through the call chain.

## References

- [Asynchronous programming with async and await](https://learn.microsoft.com/dotnet/visual-basic/programming-guide/concepts/async/)
- [Task-based asynchronous pattern](https://learn.microsoft.com/dotnet/standard/asynchronous-programming-patterns/task-based-asynchronous-pattern-tap)
- [Cancellation in managed threads](https://learn.microsoft.com/dotnet/standard/threading/cancellation-in-managed-threads)
- [Async scenarios](https://learn.microsoft.com/dotnet/csharp/asynchronous-programming/async-scenarios)
