# Chapter 028: JSON Serialization and Data Formats

Applications often need to save data or exchange it with another system. JSON is a text format that represents objects, arrays, strings, numbers, Booleans, and null values. Serialization converts an in-memory object into a data representation; deserialization reads a representation and creates an object. This chapter uses the built-in `System.Text.Json` library.

## Learning goals

You will recognize JSON syntax, serialize and deserialize simple types, configure serializer options, handle errors, use UTF-8 files, and treat external data as untrusted.

## 1. JSON building blocks

JSON objects use braces and name/value pairs. Arrays use square brackets:

```json
{
  "name": "Tea",
  "price": 4.5,
  "available": true,
  "tags": ["drink", "herbal"],
  "notes": null
}
```

Strings use double quotes. Numbers, `true`, `false`, and `null` are not quoted. JSON has no comments and does not define dates as a special primitive type; dates are usually represented using a documented string format such as ISO 8601.

JSON is a data format, not an executable program. Still, data can be large, malformed, or designed to stress the application. Validate fields and resource limits after parsing.

## 2. Serialize an object

Use `JsonSerializer.Serialize` to produce JSON:

```vb
Imports System.Text.Json

Public Class Product
    Public Property Name As String
    Public Property Price As Decimal
    Public Property IsAvailable As Boolean
End Class

Dim product As New Product With {
    .Name = "Tea",
    .Price = 4.5D,
    .IsAvailable = True
}
Dim json As String = JsonSerializer.Serialize(product)
Console.WriteLine(json)
```

By default the output is compact. Use `JsonSerializerOptions` with `WriteIndented = True` for human-readable files. Formatting whitespace changes readability, not the data meaning.

```vb
Dim options As New JsonSerializerOptions With {.WriteIndented = True}
Dim json As String = JsonSerializer.Serialize(product, options)
```

## 3. Deserialize JSON

Use `Deserialize(Of T)` to parse text into the requested type:

```vb
Dim restored As Product = JsonSerializer.Deserialize(Of Product)(json)
If restored Is Nothing Then
    Console.WriteLine("No product was found.")
Else
    Console.WriteLine(restored.Name)
End If
```

Malformed JSON can throw `JsonException`. Missing properties may remain at their default values, so successful deserialization does not prove that required business data is valid. Validate the object after parsing:

```vb
If String.IsNullOrWhiteSpace(restored.Name) OrElse restored.Price < 0D Then
    Console.WriteLine("Product data is incomplete or invalid.")
End If
```

Deserialization can also be affected by the type’s constructors and property accessibility. Keep data transfer types simple and test serialization against the target runtime and expected format.

## 4. Serializer options and property names

JSON APIs often use camelCase even when .NET properties use PascalCase. Configure a naming policy if required by the contract:

```vb
Dim options As New JsonSerializerOptions With {
    .PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
    .WriteIndented = True
}
```

Then `IsAvailable` is written as `isAvailable`. To accept property names with different casing, set `PropertyNameCaseInsensitive = True` where appropriate. Do not make the format permissive without understanding the contract; stable API schemas should specify the exact expected names and types.

Attributes such as `<JsonPropertyName("product_name")>` can override a naming policy for a particular property. This is useful when an existing API uses a special naming convention. Treat JSON property names as part of an external contract and avoid changing them without compatibility planning.

## 5. Collections, enums, and dates

Collections serialize naturally as JSON arrays:

```vb
Dim products As List(Of Product) = JsonSerializer.Deserialize(Of List(Of Product))(json)
```

Enums are commonly written as numeric values unless configured otherwise. A `JsonStringEnumConverter` can serialize names, but external data should still be validated because an unknown or numeric enum value may not be a declared choice. Dates are commonly represented in ISO 8601 form. Specify a consistent `DateTime`/`DateTimeOffset` policy and timezone expectations for APIs.

## 6. Save and load JSON files

For a small file, `File.WriteAllText` and `ReadAllText` are straightforward. Use UTF-8 and handle both I/O and JSON failures:

```vb
Dim options As New JsonSerializerOptions With {.WriteIndented = True}
Dim json As String = JsonSerializer.Serialize(product, options)
File.WriteAllText(path, json, Encoding.UTF8)
```

For loading, catch `IOException` and `JsonException` separately so the user receives a useful message. Avoid overwriting valuable user data without a clear action. For large payloads, use streaming serializer APIs to avoid loading the entire document into memory.

## 7. Security and compatibility

Treat JSON from a user, file, or network as untrusted. Limit payload size, validate required fields, and avoid deserializing arbitrary runtime types based on a value in the JSON. Never store passwords or tokens in plaintext JSON files unless a secure storage design specifically protects them.

Data formats evolve. When saving long-lived files, include a version field or design migration rules. Make unknown-field behavior and default values deliberate. If the schema changes, preserve backward compatibility or provide a migration rather than assuming old files match the new class.

Keep transport models separate from rich domain objects when the external schema differs from your internal design. A data-transfer object can use the exact property names and optional fields required by an API, while the domain model enforces stronger invariants. This separation also gives you a safe place to map untrusted values into validated application types. Document whether omitted fields use defaults, whether unknown fields are ignored, and how timestamps and decimal numbers are represented.

Test both fresh and old files.

## Complete example: product round trip

```vb
Option Strict On
Imports System.IO
Imports System.Text
Imports System.Text.Json

Public Class Product
    Public Property Name As String
    Public Property Price As Decimal
    Public Property IsAvailable As Boolean
End Class

Module Program
    Sub Main()
        Dim product As New Product With {
            .Name = "Notebook",
            .Price = 2.75D,
            .IsAvailable = True
        }
        Dim options As New JsonSerializerOptions With {
            .WriteIndented = True,
            .PropertyNamingPolicy = JsonNamingPolicy.CamelCase
        }

        Dim json As String = JsonSerializer.Serialize(product, options)
        Console.WriteLine(json)

        Try
            Dim copy As Product = JsonSerializer.Deserialize(Of Product)(json, options)
            If copy Is Nothing OrElse String.IsNullOrWhiteSpace(copy.Name) OrElse copy.Price < 0D Then
                Console.WriteLine("Product data did not pass validation.")
                Return
            End If
            Console.WriteLine($"Loaded {copy.Name}: {copy.Price:C}")
        Catch ex As JsonException
            Console.WriteLine("The JSON document is invalid.")
        End Try
    End Sub
End Module
```

For clarity, the example serializes and deserializes an in-memory string. A file-based version should also catch I/O exceptions and validate the file’s allowed size.

## Exercises

1. What is serialization?
2. Which JSON token represents no value: `null`, `false`, or `0`?
3. Why is successful deserialization not the same as valid business data?
4. What option makes output JSON human-readable with indentation?
5. What exception is commonly thrown for malformed JSON?
6. Why should long-lived JSON files have a versioning plan?

### Exercise answers

1. Converting an in-memory object or value to a data representation such as JSON text.
2. `null`.
3. Missing fields may become defaults, or values may be syntactically valid but violate application rules. Validate after parsing.
4. `WriteIndented = True` in `JsonSerializerOptions`.
5. `JsonException`.
6. The application’s object model can change; versioning or migration helps old data remain readable.

## Challenge: save a reading list

Create a small `ReadingItem` type with title and completed status. Serialize a list of two items using indented camelCase JSON, deserialize it, validate that titles are present, and print each item. Handle malformed JSON in your loading path.

### Sample solution

```vb
Option Strict On
Imports System.Text.Json

Public Class ReadingItem
    Public Property Title As String
    Public Property IsCompleted As Boolean
End Class

Module Program
    Sub Main()
        Dim items As New List(Of ReadingItem) From {
            New ReadingItem With {.Title = "Arrays", .IsCompleted = True},
            New ReadingItem With {.Title = "LINQ", .IsCompleted = False}
        }
        Dim options As New JsonSerializerOptions With {
            .WriteIndented = True,
            .PropertyNamingPolicy = JsonNamingPolicy.CamelCase
        }
        Dim json As String = JsonSerializer.Serialize(items, options)

        Try
            Dim loaded = JsonSerializer.Deserialize(Of List(Of ReadingItem))(json, options)
            If loaded Is Nothing Then Return
            For Each item As ReadingItem In loaded
                If String.IsNullOrWhiteSpace(item.Title) Then
                    Console.WriteLine("Invalid reading item.")
                Else
                    Console.WriteLine($"[{If(item.IsCompleted, "x", " ")}] {item.Title}")
                End If
            Next
        Catch ex As JsonException
            Console.WriteLine("Could not parse the reading list.")
        End Try
    End Sub
End Module
```

When adding files, wrap the read and write operations in I/O handling as well. Keep a backup or use a safe replacement strategy if the reading list contains important user data.

## Key takeaways

- JSON represents structured values using objects, arrays, strings, numbers, Booleans, and null.
- `JsonSerializer` converts between .NET values and JSON text.
- Configure naming and formatting to match the documented data contract.
- Parse errors and business validation are separate checks.
- Treat incoming data as untrusted and plan for schema changes.

## References

- [System.Text.Json overview](https://learn.microsoft.com/dotnet/standard/serialization/system-text-json/overview)
- [How to serialize and deserialize JSON](https://learn.microsoft.com/dotnet/standard/serialization/system-text-json/how-to)
- [Customize property names and values](https://learn.microsoft.com/dotnet/standard/serialization/system-text-json/customize-properties)
- [JSON security considerations](https://learn.microsoft.com/dotnet/standard/serialization/system-text-json/overview#security-information)
