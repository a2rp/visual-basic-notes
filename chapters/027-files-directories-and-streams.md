# Chapter 027: Files, Directories, and Streams

Files let an application preserve data after it exits. Directories organize files, and streams provide a way to read or write data sequentially. File operations can fail because of missing paths, permissions, or storage problems, so handle them carefully and avoid destructive assumptions.

## Learning goals

You will use `System.IO`, build paths safely, read and write text, enumerate files and directories, work with streams, handle errors, and protect existing user data.

## 1. Use `Path` to construct paths

Do not join path segments by manually adding slash characters. Use `Path.Combine`:

```vb
Dim folder As String = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
Dim filePath As String = Path.Combine(folder, "study-notes.txt")
```

`Path.Combine` uses the platform’s conventions. `Path.GetFileName`, `GetExtension`, and `GetDirectoryName` can inspect a path. A path is not proof that a file exists, and user-supplied paths must be validated for the application’s rules. Avoid hard-coding machine-specific folders into reusable code; use configuration or a known special folder.

Import `System.IO` or use fully qualified names. File names may be case-sensitive on some systems and case-insensitive on others, so do not depend on case distinctions for portability.

## 2. Read and write small text files

`File.ReadAllText` and `File.WriteAllText` are convenient for small files that fit comfortably in memory:

```vb
Dim text As String = File.ReadAllText(filePath)
File.WriteAllText(filePath, "First line" & Environment.NewLine)
```

`WriteAllText` replaces existing file contents. This can destroy data if the path is wrong. If you want to add content, use `File.AppendAllText`:

```vb
File.AppendAllText(filePath, "Another line" & Environment.NewLine)
```

For predictable text encoding, specify an encoding such as UTF-8 when using overloads that accept an `Encoding`. Make sure the reader uses the encoding expected by the file format. Avoid storing secrets in plain text unless you understand the security implications and protect access appropriately.

## 3. Check for files and handle errors

`File.Exists` can help decide whether to offer a first-run path, but it is not a guarantee that a later operation will succeed. The file may disappear or permissions may change between the check and the read. Handle the operation’s exceptions:

```vb
If Not File.Exists(filePath) Then
    Console.WriteLine("No saved notes yet.")
Else
    Try
        Console.WriteLine(File.ReadAllText(filePath))
    Catch ex As UnauthorizedAccessException
        Console.WriteLine("The application cannot access this file.")
    Catch ex As IOException
        Console.WriteLine("The file could not be read.")
    End Try
End If
```

Use the specific exceptions you can respond to. Do not show raw stack traces to users or silently ignore failure. File handling is covered by Chapter 017’s error-handling practices.

## 4. Create and enumerate directories

`Directory.CreateDirectory` creates a directory and any missing parents. It is safe to call when the directory already exists:

```vb
Dim dataFolder As String = Path.Combine(Environment.CurrentDirectory, "data")
Directory.CreateDirectory(dataFolder)
```

`Environment.CurrentDirectory` can vary depending on how the application was launched, so decide where user data belongs. For many desktop applications, an application data folder is more suitable than the current working directory.

Enumerate files with `Directory.EnumerateFiles`. It returns a sequence that can be processed as it is read; `GetFiles` returns an array all at once:

```vb
For Each path As String In Directory.EnumerateFiles(dataFolder, "*.txt")
    Console.WriteLine(Path.GetFileName(path))
Next
```

Directory enumeration can fail partway due to permissions or changes. Catch exceptions around the iteration if the application needs graceful recovery. Avoid recursive deletion unless you have verified the exact target and the user explicitly expects that operation.

## 5. Streams for larger or sequential data

A stream represents a sequence of bytes. `StreamReader` and `StreamWriter` translate text to and from a stream. Use `Using` so resources are closed even if an exception occurs:

```vb
Using writer As New StreamWriter(filePath, append:=False, encoding:=Encoding.UTF8)
    writer.WriteLine("Course notes")
    writer.WriteLine("File operations")
End Using
```

Read line by line when a file may be large:

```vb
Using reader As New StreamReader(filePath, Encoding.UTF8)
    While Not reader.EndOfStream
        Dim line As String = reader.ReadLine()
        Console.WriteLine(line)
    End While
End Using
```

The exact constructor overloads depend on the target framework. Check the API documentation and specify encoding when it is part of the file contract. Streams can also represent network responses, memory buffers, and compressed data—not only files.

## 6. Avoid data loss during updates

Writing directly to the only copy of a valuable file can leave partial data if the process stops or the disk fills. A safer update pattern is to write a temporary file in the same directory, flush and close it, then replace or move it into place using an API appropriate for the platform and recovery requirements. Keep a backup if the data matters. Atomic replacement behavior can vary across filesystems, so test the target environment.

For concurrent access, two processes can overwrite each other. Define whether the app should reject, merge, lock, or version updates. Do not treat “write succeeded” as proof that all future reads will see the desired data without a storage contract.

## 7. Security and path input

Never concatenate an untrusted path fragment into a privileged directory without checking the final resolved destination. A path containing `..` can escape a directory if not normalized and verified. Restrict allowed file names and directories, use least-privilege permissions, and avoid following attacker-controlled symbolic links where the threat model requires protection.

Do not build shell commands from file names. Pass paths as data to file APIs. For uploads or downloads, enforce file size and type limits and do not trust the extension alone. File names and contents are untrusted input.

## Complete example: save and load a small note

```vb
Option Strict On
Imports System.IO
Imports System.Text

Module Program
    Sub Main()
        Dim dataFolder As String = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "StudyNotesDemo")
        Directory.CreateDirectory(dataFolder)
        Dim path As String = Path.Combine(dataFolder, "note.txt")

        Try
            File.WriteAllText(path, "Review arrays tomorrow.", Encoding.UTF8)
            Dim saved As String = File.ReadAllText(path, Encoding.UTF8)
            Console.WriteLine(saved)
        Catch ex As UnauthorizedAccessException
            Console.WriteLine("The app cannot access its data folder.")
        Catch ex As IOException
            Console.WriteLine("The note could not be saved or loaded.")
        End Try
    End Sub
End Module
```

This demonstration overwrites one file intentionally. A real notes feature should confirm overwrite behavior, preserve user content, and define how to recover from a failed save.

## Exercises

1. Why is `Path.Combine` safer and clearer than manually adding a slash?
2. What does `File.WriteAllText` do if the target file already contains text?
3. When is `EnumerateFiles` preferable to `GetFiles`?
4. Why should file operations use `Using` for streams?
5. Why is `File.Exists` not a guarantee that a later read will succeed?
6. What risk can come from accepting arbitrary path text from a user?

### Exercise answers

1. It uses platform path separators and communicates that path segments are being combined.
2. It replaces the existing contents.
3. It can process files as they are enumerated without first allocating an array of every path, which helps with larger directories.
4. It ensures the stream is disposed and the underlying resource is released on success or exception.
5. The file or permissions may change between the check and the read; the operation itself still needs error handling.
6. A path traversal value such as `..` may escape an intended directory or access data the feature should not touch.

## Challenge: append a dated activity line

Create an application data directory, append one line containing the current UTC timestamp and a short activity message to a log file, then read and print the file line by line. Handle missing or inaccessible files with helpful messages.

### Sample solution

```vb
Option Strict On
Imports System.IO
Imports System.Text

Module Program
    Sub Main()
        Dim folder As String = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "StudyNotesLog")
        Directory.CreateDirectory(folder)
        Dim path As String = Path.Combine(folder, "activity.log")
        Dim entry As String = $"{DateTime.UtcNow:O} - Practiced file I/O"

        Try
            File.AppendAllText(path, entry & Environment.NewLine, Encoding.UTF8)
            Using reader As New StreamReader(path, Encoding.UTF8)
                While Not reader.EndOfStream
                    Console.WriteLine(reader.ReadLine())
                End While
            End Using
        Catch ex As UnauthorizedAccessException
            Console.WriteLine("The application cannot access its data directory.")
        Catch ex As IOException
            Console.WriteLine("The activity log could not be read or written.")
        End Try
    End Sub
End Module
```

The `O` format is a round-trip timestamp representation. UTC avoids local time-zone ambiguity for the log record; a user interface can convert it to local time for display.

## Key takeaways

- Use `Path` and `Directory` APIs instead of hard-coded separators.
- `ReadAllText` and `WriteAllText` suit small files; streams suit sequential or larger data.
- `WriteAllText` overwrites; use append or a carefully designed replacement strategy when appropriate.
- Dispose streams with `Using` and handle expected I/O failures.
- Treat paths and file contents as untrusted input and protect existing user data.

## References

- [File class](https://learn.microsoft.com/dotnet/api/system.io.file)
- [Directory class](https://learn.microsoft.com/dotnet/api/system.io.directory)
- [Path class](https://learn.microsoft.com/dotnet/api/system.io.path)
- [File and stream I/O](https://learn.microsoft.com/dotnet/standard/io/)
