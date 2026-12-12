# Chapter 032: Databases, SQL, and ADO.NET

Databases store structured information beyond one program run. SQL is a language for defining and querying relational data. ADO.NET provides .NET APIs for connecting to relational databases, sending commands, and reading results. This chapter introduces the concepts with parameterized SQL and safe resource handling.

## Learning goals

You will understand tables and keys, write basic SQL, connect with a data provider, execute parameterized queries, read rows, use transactions, and protect credentials and data.

## 1. Tables, rows, and keys

A relational table stores rows with named columns. A `Products` table might contain `ProductId`, `Name`, `Price`, and `Quantity`. A primary key uniquely identifies each row. A foreign key links a row to another table. Constraints can require values, enforce uniqueness, or restrict ranges.

Design tables around facts. Avoid storing several values in one comma-separated column if they need to be searched or updated individually. Choose column types that reflect the data and define constraints in the database as well as validating user input in the application.

## 2. Basic SQL queries

`SELECT` reads data, `INSERT` adds a row, `UPDATE` changes rows, and `DELETE` removes rows:

```sql
SELECT ProductId, Name, Price
FROM Products
WHERE Price < 10
ORDER BY Name;
```

The `WHERE` clause limits affected or returned rows. Omitting `WHERE` from an `UPDATE` or `DELETE` may change every row. Review destructive SQL carefully and use a transaction where appropriate.

Use explicit column lists instead of `SELECT *` in application code. Explicit lists make the data contract visible and reduce surprises when the table changes.

## 3. ADO.NET providers and connection strings

ADO.NET is a set of abstractions and provider-specific APIs. For SQL Server, current applications commonly use `Microsoft.Data.SqlClient`; other databases use their own provider. Install and use the provider appropriate to the database and target framework. A connection string contains server and database settings and may contain sensitive credentials.

Store secrets in a secret manager, managed identity, or environment-specific configuration. Never commit passwords or access tokens. Use encrypted connections when supported and least-privilege database accounts. Do not include connection strings in error messages or logs.

## 4. Open a connection and execute a command

ADO.NET objects such as connections, commands, and readers implement `IDisposable`. Use `Using` blocks to release them reliably. Open a connection only when needed; providers generally pool connections behind the scenes.

```vb
Using connection As New SqlConnection(connectionString)
    Await connection.OpenAsync(token)
    Using command As New SqlCommand(
        "SELECT Name FROM Products WHERE ProductId = @id", connection)
        command.Parameters.Add("@id", SqlDbType.Int).Value = productId
        Dim name As Object = Await command.ExecuteScalarAsync(token)
    End Using
End Using
```

The example uses `SqlConnection`, `SqlCommand`, and `SqlDbType` from the SQL Server client provider. `ExecuteScalar` returns the first column of the first row. Other common methods are `ExecuteNonQuery` for insert/update/delete commands and `ExecuteReader` for multiple rows.

## 5. Always parameterize user values

Never create SQL by concatenating user input:

```vb
' Unsafe: user text can change the meaning of the SQL statement.
Dim sql As String = "SELECT * FROM Users WHERE Name = '" & input & "'"
```

Use parameters:

```vb
Using command As New SqlCommand(
    "SELECT UserId FROM Users WHERE Name = @name", connection)
    command.Parameters.Add("@name", SqlDbType.NVarChar, 100).Value = input
End Using
```

Parameters treat the value as data and help prevent SQL injection. Specify appropriate database types and sizes. Parameters are for values, not table or column names; dynamic identifiers require strict allow-lists and correct quoting, not user-controlled concatenation.

## 6. Read multiple rows

`SqlDataReader` provides a forward-only way to read results. Keep the connection open while reading and dispose both reader and command:

```vb
Using command As New SqlCommand(
    "SELECT ProductId, Name, Price FROM Products ORDER BY Name", connection)
    Using reader As SqlDataReader = Await command.ExecuteReaderAsync(token)
        While Await reader.ReadAsync(token)
            Dim id As Integer = reader.GetInt32(0)
            Dim name As String = reader.GetString(1)
            Dim price As Decimal = reader.GetDecimal(2)
            Console.WriteLine($"{id}: {name} - {price:C}")
        End While
    End Using
End Using
```

Database columns can be `NULL`. Check `reader.IsDBNull(index)` before calling a typed getter for a nullable column. Do not assume row order unless the query contains `ORDER BY`.

## 7. Transactions and consistency

A transaction groups operations so they succeed or fail together. For a transfer between accounts, both the debit and credit must commit, or neither should. Use a transaction supported by the provider, commit only after every operation succeeds, and roll back on failure. Keep transactions short to reduce locks and contention.

Use database constraints to protect important invariants even when multiple applications can write to the same tables. Application validation improves feedback, but database constraints protect shared data. Understand isolation levels and concurrency before designing multi-user updates.

## 8. Async, timeouts, and error handling

Use asynchronous provider methods in responsive applications and pass cancellation tokens when supported. Configure command timeouts for the operation. Handle expected database exceptions at an application boundary, log safe diagnostic details, and do not show server names or credentials to end users.

Do not retry non-idempotent commands blindly. A timeout does not prove that the server did not complete a write. Use idempotency keys or transaction design where duplicate requests are possible. For complex applications, an ORM can reduce mapping work, but it does not remove the need to understand SQL, indexes, transactions, and security.

## Complete example: parameterized product lookup

```vb
Option Strict On
Imports Microsoft.Data.SqlClient
Imports System.Data
Imports System.Threading
Imports System.Threading.Tasks

Module Program
    Async Function FindProductNameAsync(
        connectionString As String,
        productId As Integer,
        token As CancellationToken) As Task(Of String)

        Using connection As New SqlConnection(connectionString)
            Await connection.OpenAsync(token)
            Using command As New SqlCommand(
                "SELECT Name FROM Products WHERE ProductId = @id", connection)
                command.Parameters.Add("@id", SqlDbType.Int).Value = productId
                Dim result As Object = Await command.ExecuteScalarAsync(token)
                If result Is Nothing OrElse result Is DBNull.Value Then Return Nothing
                Return Convert.ToString(result)
            End Using
        End Using
    End Function
End Module
```

The caller should obtain `connectionString` from secure configuration, validate the identifier, and distinguish a missing product from a database failure. This method does not include credentials or a real server name.

## Exercises

1. What does a primary key identify?
2. Why is `SELECT *` often avoided in application queries?
3. What is the purpose of a SQL parameter?
4. When is `ExecuteNonQuery` appropriate?
5. Why must a data reader be disposed?
6. What guarantee does a transaction provide for grouped updates?
7. Why is application validation not a replacement for database constraints?

### Exercise answers

1. A unique row in a table.
2. It hides the expected data contract and can create unexpected behavior when columns change.
3. It sends a value as data rather than merging it into the SQL statement text, helping prevent injection and type errors.
4. For commands such as inserts, updates, or deletes that do not return a result set.
5. It owns resources and usually keeps the connection busy while rows are read.
6. The operations can commit together or roll back together, preserving consistency.
7. Other applications and concurrent writes can bypass the current UI; database constraints protect the shared store.

## Challenge: safe quantity update

Write an asynchronous method that updates a product quantity using `@quantity` and `@id` parameters. Reject negative quantity, return whether a row was updated, and ensure connection/command disposal. Do not construct SQL from user values.

### Sample solution

```vb
Option Strict On
Imports Microsoft.Data.SqlClient
Imports System.Data
Imports System.Threading
Imports System.Threading.Tasks

Module Program
    Async Function UpdateQuantityAsync(
        connectionString As String,
        productId As Integer,
        quantity As Integer,
        token As CancellationToken) As Task(Of Boolean)

        If productId <= 0 Then Throw New ArgumentOutOfRangeException(NameOf(productId))
        If quantity < 0 Then Throw New ArgumentOutOfRangeException(NameOf(quantity))

        Using connection As New SqlConnection(connectionString)
            Await connection.OpenAsync(token)
            Using command As New SqlCommand(
                "UPDATE Products SET Quantity = @quantity WHERE ProductId = @id", connection)
                command.Parameters.Add("@quantity", SqlDbType.Int).Value = quantity
                command.Parameters.Add("@id", SqlDbType.Int).Value = productId
                Dim changed As Integer = Await command.ExecuteNonQueryAsync(token)
                Return changed = 1
            End Using
        End Using
    End Function
End Module
```

For a concurrent inventory system, a check-then-update may still race. Consider an atomic update condition such as `Quantity >= @requested`, a transaction, and a clear concurrency policy.

## Key takeaways

- SQL queries should use explicit columns and carefully reviewed filters.
- Use provider parameters for all user-supplied values; never concatenate them into SQL.
- Dispose connections, commands, and readers with `Using`.
- Handle nullable database columns and missing rows explicitly.
- Transactions and database constraints protect shared data consistency.
- Store credentials securely and retry writes only with a safe idempotency plan.

## References

- [ADO.NET overview](https://learn.microsoft.com/dotnet/framework/data/adonet/)
- [Microsoft.Data.SqlClient](https://learn.microsoft.com/sql/connect/ado-net/introduction-microsoft-data-sqlclient-namespace)
- [ADO.NET parameters](https://learn.microsoft.com/dotnet/framework/data/adonet/configuring-parameters-and-parameter-data-types)
- [SQL injection](https://learn.microsoft.com/sql/relational-databases/security/sql-injection)
